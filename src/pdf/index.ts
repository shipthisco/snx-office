import type { EditorOptions, OfficeEditor } from '../core/types';
import { PdfEditor } from './editor';
import css from './pdf.css?inline';

function injectCss(doc: Document): void {
  if (doc.head.querySelector('style[data-snx-office="pdf"]')) return;
  const s = doc.createElement('style');
  s.dataset['snxOffice'] = 'pdf';
  s.textContent = css;
  doc.head.append(s);
}

export function createPdfEditor(host: HTMLElement, options: EditorOptions): OfficeEditor {
  injectCss(host.ownerDocument);
  return new PdfEditor(host, options);
}

export { PdfEditor };
