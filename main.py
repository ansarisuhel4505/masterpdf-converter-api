import os
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
from typing import Optional

import httpx
import openpyxl
import pdfplumber
import pypdfium2 as pdfium
from fastapi import Depends, FastAPI, Header, HTTPException
from fastapi.responses import JSONResponse, Response
from pdf2docx import Converter as Pdf2DocxConverter
from pptx import Presentation
from pptx.util import Inches
from pydantic import BaseModel
from pypdf import PdfReader

app = FastAPI(title="MasterPdf Self-Hosted Converter API", version="1.0.0")

API_KEY = os.getenv("CONVERTER_API_KEY", "").strip()
MAX_DOWNLOAD_BYTES = 100 * 1024 * 1024  # 100 MB


def verify_api_key(x_api_key: Optional[str] = Header(default=None)):
    if API_KEY and x_api_key != API_KEY:
        raise HTTPException(status_code=401, detail="Invalid or missing API key.")


class ConvertRequest(BaseModel):
    file_url: str
    filename: Optional[str] = "input.pdf"
    password: Optional[str] = ""
    quality: Optional[int] = 60
    format: Optional[str] = "jpg"
    level: Optional[str] = "pdfa1b"
    ocr: Optional[bool] = False
    lang: Optional[str] = "eng"


async def download_file(url: str, dest: Path) -> Path:
    if not url.startswith(("https://", "http://")):
        raise HTTPException(status_code=400, detail="Invalid file URL.")
    async with httpx.AsyncClient(timeout=45.0, follow_redirects=True) as client:
        resp = await client.get(url)
        if resp.status_code != 200:
            raise HTTPException(status_code=400, detail=f"Failed to download source file (HTTP {resp.status_code}).")
        if len(resp.content) > MAX_DOWNLOAD_BYTES:
            raise HTTPException(status_code=413, detail="File exceeds 100 MB limit.")
        dest.write_bytes(resp.content)
    return dest


def run_cmd(cmd: list[str], timeout: int = 120):
    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "Command failed").strip()
        raise HTTPException(status_code=500, detail=err[:400])
    return proc


@app.get("/health")
def health():
    return {"status": "ok", "service": "masterpdf-converter-api"}


# 1. Word / Excel / PPT / HTML -> PDF (LibreOffice)
@app.post("/office-to-pdf", dependencies=[Depends(verify_api_key)])
async def office_to_pdf(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ext = Path(req.filename or "doc.docx").suffix or ".docx"
        src = await download_file(req.file_url, tmp_dir / f"input{ext}")
        run_cmd(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp_dir), str(src)])
        out_pdf = tmp_dir / "input.pdf"
        if not out_pdf.exists():
            raise HTTPException(status_code=500, detail="LibreOffice did not produce a PDF.")
        return Response(content=out_pdf.read_bytes(), media_type="application/pdf")


# 2. PDF -> Word (.docx)
@app.post("/pdf-to-word", dependencies=[Depends(verify_api_key)])
async def pdf_to_word(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        out_docx = tmp_dir / "output.docx"
        cv = Pdf2DocxConverter(str(src))
        try:
            cv.convert(str(out_docx))
        finally:
            cv.close()
        return Response(
            content=out_docx.read_bytes(),
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )


# 3. PDF -> Excel (.xlsx)
@app.post("/pdf-to-excel", dependencies=[Depends(verify_api_key)])
async def pdf_to_excel(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Extracted Tables"
        rows_added = 0

        with pdfplumber.open(str(src)) as pdf:
            for page in pdf.pages:
                tables = page.extract_tables() or []
                for table in tables:
                    for row in table:
                        ws.append([cell if cell is not None else "" for cell in row])
                        rows_added += 1
                    ws.append([])

        if rows_added == 0:
            raise HTTPException(status_code=400, detail="No structured tables found in this PDF.")

        out_xlsx = tmp_dir / "output.xlsx"
        wb.save(str(out_xlsx))
        return Response(
            content=out_xlsx.read_bytes(),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


# 4. PDF -> PowerPoint (.pptx)
@app.post("/pdf-to-pptx", dependencies=[Depends(verify_api_key)])
async def pdf_to_pptx(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        pdf = pdfium.PdfDocument(str(src))
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        blank_layout = prs.slide_layouts[6]

        for i in range(len(pdf)):
            page = pdf[i]
            bitmap = page.render(scale=2.0)
            img_path = tmp_dir / f"slide_{i}.png"
            bitmap.to_pil().save(str(img_path), format="PNG")
            slide = prs.slides.add_slide(blank_layout)
            slide.shapes.add_picture(str(img_path), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height)

        out_pptx = tmp_dir / "output.pptx"
        prs.save(str(out_pptx))
        return Response(
            content=out_pptx.read_bytes(),
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )


# 5. PDF -> Images (ZIP of JPG/PNG)
@app.post("/pdf-to-images", dependencies=[Depends(verify_api_key)])
async def pdf_to_images(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        fmt = "PNG" if (req.format or "").lower() == "png" else "JPEG"
        ext = "png" if fmt == "PNG" else "jpg"
        pdf = pdfium.PdfDocument(str(src))
        zip_path = tmp_dir / "images.zip"

        with zipfile.ZipFile(str(zip_path), "w", zipfile.ZIP_DEFLATED) as zf:
            for i in range(len(pdf)):
                bitmap = pdf[i].render(scale=2.0)
                img_path = tmp_dir / f"page_{i + 1}.{ext}"
                bitmap.to_pil().save(str(img_path), format=fmt, quality=90)
                zf.write(str(img_path), arcname=img_path.name)

        return Response(content=zip_path.read_bytes(), media_type="application/zip")


# 6. Compress PDF (Ghostscript)
@app.post("/compress-pdf", dependencies=[Depends(verify_api_key)])
async def compress_pdf(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        out_pdf = tmp_dir / "compressed.pdf"
        q = req.quality or 60
        preset = "/screen" if q < 35 else "/ebook" if q < 75 else "/printer"
        run_cmd([
            "gs", "-sDEVICE=pdfwrite", "-dCompatibilityLevel=1.4",
            f"-dPDFSETTINGS={preset}", "-dNOPAUSE", "-dQUIET", "-dBATCH",
            f"-sOutputFile={out_pdf}", str(src),
        ])
        return Response(content=out_pdf.read_bytes(), media_type="application/pdf")


# 7. Protect PDF (qpdf)
@app.post("/protect-pdf", dependencies=[Depends(verify_api_key)])
async def protect_pdf(req: ConvertRequest):
    if not req.password:
        raise HTTPException(status_code=400, detail="Password is required.")
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        out_pdf = tmp_dir / "protected.pdf"
        run_cmd(["qpdf", "--encrypt", req.password, req.password, "256", "--", str(src), str(out_pdf)])
        return Response(content=out_pdf.read_bytes(), media_type="application/pdf")


# 8. Unlock PDF (qpdf)
@app.post("/unlock-pdf", dependencies=[Depends(verify_api_key)])
async def unlock_pdf(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        out_pdf = tmp_dir / "unlocked.pdf"
        cmd = ["qpdf", f"--password={req.password or ''}", "--decrypt", str(src), str(out_pdf)]
        run_cmd(cmd)
        return Response(content=out_pdf.read_bytes(), media_type="application/pdf")


# 9. Repair PDF (qpdf)
@app.post("/repair-pdf", dependencies=[Depends(verify_api_key)])
async def repair_pdf(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        out_pdf = tmp_dir / "repaired.pdf"
        run_cmd(["qpdf", str(src), str(out_pdf)])
        return Response(content=out_pdf.read_bytes(), media_type="application/pdf")


# 10. OCR PDF -> Searchable PDF (ocrmypdf)
@app.post("/ocr-pdf", dependencies=[Depends(verify_api_key)])
async def ocr_pdf(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        out_pdf = tmp_dir / "ocr.pdf"
        run_cmd(["ocrmypdf", "--force-ocr", "-l", req.lang or "eng", str(src), str(out_pdf)], timeout=180)
        return Response(content=out_pdf.read_bytes(), media_type="application/pdf")


# 11. Extract Text (for AI Summarizer, Translate, Compare, Markdown)
@app.post("/extract-text", dependencies=[Depends(verify_api_key)])
async def extract_text(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        src = await download_file(req.file_url, tmp_dir / "input.pdf")
        reader = PdfReader(str(src))
        text = "\n\n".join((page.extract_text() or "") for page in reader.pages).strip()

        # Fallback to OCR if scanned PDF has no selectable text
        if not text and req.ocr:
            ocr_out = tmp_dir / "ocr.pdf"
            run_cmd(["ocrmypdf", "--force-ocr", "-l", req.lang or "eng", str(src), str(ocr_out)], timeout=180)
            reader = PdfReader(str(ocr_out))
            text = "\n\n".join((page.extract_text() or "") for page in reader.pages).strip()

        return JSONResponse({"success": True, "text": text})
