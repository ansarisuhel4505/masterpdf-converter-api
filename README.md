# MasterPdf Converter API

Self-hosted FastAPI + Docker microservice powering PDF & Office conversions for [MasterPdf](https://pdftools.suhelansari.tech).

## Engines
- **LibreOffice** (Word/Excel/PPT → PDF)
- **pdf2docx / pdfplumber / pypdfium2** (PDF → Word/Excel/PPT/Images)
- **Ghostscript** (Compress PDF)
- **qpdf** (Protect / Unlock / Repair PDF)
- **OCRmyPDF & Tesseract** (OCR & Text Extraction)

## Environment Variables
- `CONVERTER_API_KEY`: Secret key passed via `x-api-key` header.
