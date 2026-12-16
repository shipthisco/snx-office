/**
 * Headless PDF API: open a PDF with snx-office's bundled pdf.js (worker, cmaps, fonts resolved from the
 * package assets — no CDN) and render pages to a canvas yourself. Import from '@shipthisco/snx-office/pdf'.
 */
import { openPdf } from '../pdf/pdfjs';
import type { PDFDocumentProxy } from '../pdf/pdfjs';

export type { PDFDocumentProxy, PDFPageProxy, PageViewport, RenderTask } from '../pdf/pdfjs';

/** Open a PDF from bytes or a URL (fetched with plain fetch, no credentials). */
export async function loadPdf(source: ArrayBuffer | Uint8Array | string): Promise<PDFDocumentProxy> {
  let bytes: Uint8Array;
  if (typeof source === 'string') {
    const resp = await fetch(source);
    if (!resp.ok) throw new Error(`Could not download the PDF (${resp.status})`);
    bytes = new Uint8Array(await resp.arrayBuffer());
  } else {
    bytes = source instanceof Uint8Array ? source : new Uint8Array(source);
  }
  const { doc } = await openPdf(bytes, { askPassword: async () => null, workerRendering: false });
  return doc;
}

/** Render one page (1-based) into a canvas at the given scale; returns the viewport used. */
export async function renderPdfPage(doc: PDFDocumentProxy, pageNumber: number, canvas: HTMLCanvasElement, scale = 1) {
  const page = await doc.getPage(pageNumber);
  const viewport = page.getViewport({ scale });
  canvas.width = Math.floor(viewport.width);
  canvas.height = Math.floor(viewport.height);
  await page.render({ canvas, canvasContext: canvas.getContext('2d')!, viewport }).promise;
  return viewport;
}
