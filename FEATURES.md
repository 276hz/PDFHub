# PDFHub 2.0 — Feature status

## Implemented in this source build

| Area | Tool | Actual behavior |
|---|---|---|
| Organize | Merge, split, extract, delete, copy | Browser-side PDF object operations |
| Organize | Reorder, rotate individual pages | Rendered thumbnails, drag-and-drop ordering, page rotation |
| Convert | JPG/PNG/WebP to PDF | Image embedding into PDF pages |
| Convert | PDF to JPG/PNG | PDF.js rendering and ZIP export |
| Convert | PDF to TXT/Markdown | Extracts existing PDF text layer |
| Convert | PDF to DOCX/XLSX/PPTX | Generates Office files from extracted text; layout is not preserved |
| Convert | DOCX/XLSX/PPTX to PDF | Extracts text or worksheet cells; not a full Office renderer |
| Convert | Web page to PDF workflow | Opens URL in a new tab; user invokes browser Print → Save as PDF |
| Optimize | Rasterized compression | Renders pages to JPEG at selectable resolution; may increase size and removes selectable text |
| Edit | Text and vector-shape overlay | Adds new objects; does not edit existing page text |
| Edit | Crop, watermark, page numbers, metadata | Updates PDF page boxes, adds overlays, or updates document metadata |
| Repair | Best-effort re-save | Rebuilds a PDF from pages that pdf-lib can successfully read |
| Security | Visual signature | Drawn signature mark on first page; not a cryptographic digital signature |
| Security | Form filling/creation | AcroForm text and checkbox support; simple sample form creation |
| Security | Redaction | Burns black rectangle into rendered page image and rasterizes page; requires manual verification |
| OCR | OCR text + searchable image PDF | Tesseract OCR on image files and every page of a PDF; adds invisible OCR text layer |
| Utility | Local summary | Extractive frequency-based summary, not generative AI |
| Utility | Camera scan | Captures camera frames and assembles them into PDF |
| Utility | Compare | Compares extracted text page by page, not pixel-level appearance |

## Not implemented / requires a different engine

- True PDF/A conversion and conformance validation.
- PDF password encryption and decryption.
- Certified cryptographic signatures and signature validation.
- High-fidelity PDF ↔ Word/Excel/PowerPoint layout conversion.
- Generative AI summaries and translation. Those require an inference model; a free, fully local model would need to be separately bundled and tested against browser memory and device constraints.
- Forensic-grade redaction verification.
- Advanced PDF repair for structurally damaged files.

The implementation avoids presenting these unavailable capabilities as working buttons.
