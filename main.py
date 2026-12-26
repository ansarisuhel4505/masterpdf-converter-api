import os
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
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, Response
from pdf2docx import Converter as Pdf2DocxConverter
from pptx import Presentation
from pptx.util import Inches
from pydantic import BaseModel
from pypdf import PdfReader

app = FastAPI(title="MasterPdf Self-Hosted Converter API", version="2.0.0")

# Allow frontend pre-warming & direct calls from MasterPdf
app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "https://pdftools.suhelansari.tech",
        "https://www.suhelansari.tech",
        "https://suhelansari.tech",
        "http://localhost:3000",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

API_KEY = os.getenv("CONVERTER_API_KEY", "").strip()
MAX_DOWNLOAD_BYTES = 100 * 1024 * 1024  # 100 MB
IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tiff", ".tif", ".gif"}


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
            raise HTTPException(
                status_code=400,
                detail=f"Failed to download source file (HTTP {resp.status_code}).",
            )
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


def guess_ext(url: str, filename: Optional[str]) -> str:
    if filename and "." in filename:
        return Path(filename).suffix.lower()
    clean_url = url.split("?")[0]
    ext = Path(clean_url).suffix.lower()
    return ext or ".pdf"


@app.get("/health")
def health():
    return {"status": "ok", "service": "masterpdf-converter-api", "version": "2.0.0"}


# 1. Word / Excel / PPT / HTML -> PDF (LibreOffice)
@app.post("/office-to-pdf", dependencies=[Depends(verify_api_key)])
async def office_to_pdf(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ext = guess_ext(req.file_url, req.filename)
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
            bitmap = pdf[i].render(scale=1.5)
            img_path = tmp_dir / f"slide_{i}.jpg"
            bitmap.to_pil().convert("RGB").save(str(img_path), format="JPEG", quality=88)
            slide = prs.slides.add_slide(blank_layout)
            slide.shapes.add_picture(
                str(img_path), Inches(0), Inches(0), width=prs.slide_width, height=prs.slide_height
            )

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
                bitmap = pdf[i].render(scale=1.6)
                img_path = tmp_dir / f"page_{i + 1}.{ext}"
                pil_img = bitmap.to_pil()
                if fmt == "JPEG":
                    pil_img = pil_img.convert("RGB")
                pil_img.save(str(img_path), format=fmt, quality=88)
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
        run_cmd(["qpdf", f"--password={req.password or ''}", "--decrypt", str(src), str(out_pdf)])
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


# 10. FAST OCR PDF / Image -> Searchable PDF
@app.post("/ocr-pdf", dependencies=[Depends(verify_api_key)])
async def ocr_pdf(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ext = guess_ext(req.file_url, req.filename)
        src = await download_file(req.file_url, tmp_dir / f"input{ext}")
        out_pdf = tmp_dir / "ocr.pdf"
        lang = req.lang or "eng"

        # Fast path for images: direct tesseract -> searchable PDF (2-4 seconds)
        if ext in IMAGE_EXTS:
            out_base = tmp_dir / "ocr_img"
            run_cmd(["tesseract", str(src), str(out_base), "-l", lang, "--oem", "1", "pdf"], timeout=90)
            return Response(content=(tmp_dir / "ocr_img.pdf").read_bytes(), media_type="application/pdf")

        # Fast path for PDFs: skip existing text & disable slow PDF/A Ghostscript re-encoding
        run_cmd([
            "ocrmypdf",
            "--skip-text",
            "--optimize", "0",
            "--output-type", "pdf",
            "--fast-web-view", "0",
            "--jobs", "2",
            "-l", lang,
            str(src),
            str(out_pdf),
        ], timeout=180)
        return Response(content=out_pdf.read_bytes(), media_type="application/pdf")


# 11. ULTRA-FAST Extract Text (Instant pypdf + fast tesseract fallback for scanned PDFs/images)
@app.post("/extract-text", dependencies=[Depends(verify_api_key)])
async def extract_text(req: ConvertRequest):
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ext = guess_ext(req.file_url, req.filename)
        src = await download_file(req.file_url, tmp_dir / f"input{ext}")
        lang = req.lang or "eng"

        # Direct image OCR (2-3 seconds)
        if ext in IMAGE_EXTS:
            proc = run_cmd(["tesseract", str(src), "stdout", "-l", lang, "--oem", "1"], timeout=60)
            return JSONResponse({"success": True, "text": proc.stdout.strip()})

        # Step 1: Instant native text extraction (<0.5s)
        reader = PdfReader(str(src))
        text = "\n\n".join((page.extract_text() or "") for page in reader.pages).strip()

        # Step 2: Fast page-by-page Tesseract fallback ONLY if PDF has no text & ocr=True
        if not text and req.ocr:
            pdf = pdfium.PdfDocument(str(src))
            max_pages = min(len(pdf), 10)  # Cap to 10 pages to stay well under 60s timeout
            ocr_parts = []
            for i in range(max_pages):
                bitmap = pdf[i].render(scale=1.5)
                img_path = tmp_dir / f"p_{i}.png"
                bitmap.to_pil().save(str(img_path), format="PNG")
                proc = subprocess.run(
                    ["tesseract", str(img_path), "stdout", "-l", lang, "--oem", "1"],
                    capture_output=True,
                    text=True,
                    timeout=30,
                )
                if proc.returncode == 0 and proc.stdout.strip():
                    ocr_parts.append(f"--- Page {i + 1} ---\n{proc.stdout.strip()}")
            text = "\n\n".join(ocr_parts).strip()

        return JSONResponse({"success": True, "text": text})
