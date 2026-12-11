# PDFHub 2.0.0 — Local-first document studio

An independent browser-based PDF and document toolkit. No PDFHub upload backend, account, database, analytics, or paid API is required. Files are processed locally wherever the browser libraries support it.

## Implemented workflows

- PDF merge, split, extract, delete, rotate, copy, drag-and-drop organize/reorder, per-page rotation/removal.
- Image to PDF (JPG, PNG, WebP), PDF to PNG/JPG ZIP, PDF text and Markdown extraction.
- PDF to DOCX, XLSX and PPTX (text extraction based); DOCX/XLSX/PPTX to PDF (text/table extraction based).
- Page numbering, text watermark, crop box, text/shape overlay, metadata editor, best-effort repair/re-save.
- Rasterized PDF optimization with explicit selectable-text loss warning.
- Signature drawing, AcroForm text/checkbox filling, sample fillable form creation.
- Coordinate-based visual redaction by rasterizing pages and burning black rectangles into selected pages.
- OCR via Tesseract.js (language data downloaded on first use); local extractive summary; camera scan to PDF.
- Text-layer comparison between two PDFs; browser print-to-PDF workflow.

## Important technical limitations

This is not full commercial iLovePDF parity. PDF-to-Office conversions extract text and cannot preserve complex layouts, fonts, images, tables, charts, or pagination reliably. Office-to-PDF conversions are text/table reconstructions, not faithful renderers. PPTX-to-PDF extracts slide text only. OCR processes all pages of PDF inputs and can emit both extracted text and an image-backed PDF with an invisible OCR text layer. The summary is extractive/heuristic and is not generative AI. AI translation and cloud-generated summaries are intentionally not included because this zero-cost, no-API architecture does not rely on paid inference services. Compare checks extracted text, not visual pixel differences.

Rasterized compression and redaction flatten pages into images. This removes selectable text and form/vector semantics. Redaction must be visually checked before sharing; this implementation is a convenience workflow, not a certified forensic redaction product. A PDF/A output is not advertised because standards conformance requires a validator such as veraPDF and embedded font/color-profile requirements. Password encryption/decryption and PDF/A conversion are not implemented in this build. pdf-lib does not implement PDF encryption, while PDF/A conformance requires specialized validation and preservation checks. Do not use this tool to claim cryptographic signatures or certified e-signatures: the signature tool places a drawn mark visually.

## Develop

```bash
npm install
npm run dev
```

## Test and build

```bash
npm test
npm run build
npm run preview
```

## Render Static Site

- Service type: Static Site
- Build command: `npm install && npm run build`
- Publish directory: `dist`
- `render.yaml` includes headers and static-site configuration.

Render's free static hosting is subject to workspace bandwidth and build-pipeline quotas. A free tier is not unlimited and may be suspended or incur charges if a payment method is enabled and quotas are exceeded. Review current Render pricing/usage before deploying.

## Privacy

The app does not upload selected files to a PDFHub server. External requests are currently used for Google Fonts and Tesseract language data on first OCR use. Self-host those assets if a fully offline deployment is required. Browser memory, CPU, device limits, file content, and browser compatibility affect performance.

## Licenses

Review upstream licenses and notices for all dependencies before redistribution. This project is not affiliated with iLovePDF.

The OCR engine's worker/core and language data may be fetched from public CDNs on first use. The app's CSP allows only the specific font/OCR asset origins currently used. For a fully offline build, vendor the Tesseract worker, WASM core, and traineddata into the static assets and update the CSP accordingly.
