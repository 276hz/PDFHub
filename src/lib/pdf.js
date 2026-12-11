import { PDFDocument, rgb, degrees } from 'pdf-lib';
import * as pdfjsLib from 'pdfjs-dist';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import JSZip from 'jszip';
import fontkit from '@pdf-lib/fontkit';

pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl;
export async function embedUnicodeFont(doc) {
  doc.registerFontkit(fontkit);
  const response = await fetch('/fonts/NotoSans-Regular.ttf');
  if (!response.ok) throw new Error('Không tải được font Unicode cục bộ.');
  return doc.embedFont(await response.arrayBuffer(), { subset: true });
}
export { PDFDocument, rgb, degrees, pdfjsLib, JSZip };

export const readPdf = async file => PDFDocument.load(await file.arrayBuffer());
export const savePdf = async (doc, filename) => { const bytes = await doc.save({ useObjectStreams: true }); download(new Blob([bytes], { type: 'application/pdf' }), filename); return bytes.byteLength; }
export function download(blob, filename) {
  const url = URL.createObjectURL(blob), a = document.createElement('a');
  a.href = url; a.download = filename; a.rel = 'noopener'; a.click();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}
export async function renderPageToCanvas(file, pageNumber, scale=1.2, password) {
  const task = pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()), password });
  const pdf = await task.promise, page = await pdf.getPage(pageNumber);
  const viewport = page.getViewport({ scale }), canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
  await page.render({ canvas, canvasContext: canvas.getContext('2d'), viewport }).promise;
  return { canvas, pdf, page, viewport };
}
export async function extractPdfText(file, password) {
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()), password }).promise;
  const pages = [];
  for (let n=1; n<=pdf.numPages; n++) {
    const page = await pdf.getPage(n), content = await page.getTextContent();
    pages.push(content.items.map(x => x.str).join(' '));
  }
  return pages;
}
export async function canvasBlob(canvas, type='image/png', quality=.92) {
  return new Promise((resolve, reject) => canvas.toBlob(b => b ? resolve(b) : reject(new Error('Không thể tạo ảnh.')), type, quality));
}
export async function zipDownload(entries, filename) {
  const zip = new JSZip(); for (const [name, blob] of entries) zip.file(name, blob);
  download(await zip.generateAsync({ type:'blob', compression:'DEFLATE', compressionOptions:{level:5} }), filename);
}
