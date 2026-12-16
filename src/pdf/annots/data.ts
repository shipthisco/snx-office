/** Cached pdf.js getAnnotations per page proxy (pdf.js does not cache it; links, annotations and forms all need it). */
import type { PDFPageProxy } from '../pdfjs';
import type { PdfjsAnnot } from './import';

const cache = new WeakMap<PDFPageProxy, Promise<PdfjsAnnot[]>>();

export function pageAnnotations(page: PDFPageProxy): Promise<PdfjsAnnot[]> {
  let p = cache.get(page);
  if (!p) {
    p = page.getAnnotations({ intent: 'display' }).then(
      (l) => l as PdfjsAnnot[],
      () => []
    );
    cache.set(page, p);
  }
  return p;
}
