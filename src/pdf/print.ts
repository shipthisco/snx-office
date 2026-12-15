/**
 * Print: rasterise each page at print resolution (150 dpi, print intent so print-only annotations
 * appear), one at a time, into compressed PNG blobs, and print them from a hidden iframe sized in
 * physical units. A progress overlay allows cancelling long documents.
 */
import { h } from '../core/dom';
import { outputScale } from './geometry';
import type { PDFPageProxy } from './pdfjs';

/** What print needs: the viewer, or a freshly opened saved copy (when there are unsaved edits). */
export interface PrintSource {
  readonly pageCount: number;
  getPage(i: number): Promise<PDFPageProxy>;
  /** Extra user rotation of page i. */
  pageRotation?(i: number): number;
}

const PRINT_DPI = 150;
const MAX_PRINT_PIXELS = 24_000_000;

export interface PrintJob {
  cancel(): void;
  done: Promise<boolean>;
}

export function printDocument(viewer: PrintSource, overlayHost: HTMLElement, t: (s: string) => string): PrintJob {
  let cancelled = false;
  const n = viewer.pageCount;
  const bar = h('progress', { max: String(n), value: '0' });
  const label = h('span', {}, t('Preparing document for printing…'));
  const cancelBtn = h('button', { type: 'button', class: 'snx-pdf-btn', 'data-testid': 'pdf-print-cancel', onclick: () => (cancelled = true) }, t('Cancel'));
  const overlay = h('div', { class: 'snx-dialog snx-pdf-print-progress', 'data-testid': 'pdf-print-progress', role: 'dialog' }, label, bar, cancelBtn);
  overlayHost.append(overlay);
  const urls: string[] = [];

  const done = (async (): Promise<boolean> => {
    const imgs: string[] = [];
    try {
      for (let i = 0; i < n; i++) {
        if (cancelled) return false;
        const page = await viewer.getPage(i);
        const rotation = (page.rotate + (viewer.pageRotation?.(i) ?? 0)) % 360;
        const vp1 = page.getViewport({ scale: 1, rotation });
        const k = PRINT_DPI / 72;
        const os = outputScale(vp1.width, vp1.height, k, MAX_PRINT_PIXELS);
        const vp = page.getViewport({ scale: os, rotation });
        const c = document.createElement('canvas');
        c.width = Math.floor(vp.width);
        c.height = Math.floor(vp.height);
        await page.render({ canvas: c, viewport: vp, intent: 'print' }).promise;
        const blob = await new Promise<Blob | null>((r) => c.toBlob(r, 'image/png'));
        c.width = c.height = 0;
        if (!blob) continue;
        const url = URL.createObjectURL(blob);
        urls.push(url);
        // Physical size in inches from PDF points (1/72 in).
        imgs.push(`<img src="${url}" style="width:${(vp1.width / 72).toFixed(3)}in;height:${(vp1.height / 72).toFixed(3)}in">`);
        bar.value = i + 1;
        label.textContent = t('Preparing page') + ` ${i + 1} / ${n}`;
      }
      if (cancelled) return false;
      const frame = h('iframe', { class: 'snx-pdf-print-frame', 'aria-hidden': 'true', title: 'print' });
      document.body.append(frame);
      const d = frame.contentDocument!;
      const first = await viewer.getPage(0);
      const v0 = first.getViewport({ scale: 1 });
      d.open();
      d.write(
        `<!doctype html><html><head><style>@page{size:${v0.width}pt ${v0.height}pt;margin:0}html,body{margin:0;padding:0}` +
          `img{display:block;page-break-after:always;break-after:page}img:last-child{page-break-after:auto;break-after:auto}</style></head><body>${imgs.join('')}</body></html>`
      );
      d.close();
      await Promise.all(Array.from(d.images).map((im) => (im.complete ? Promise.resolve() : im.decode().catch(() => undefined))));
      overlay.remove();
      const w = frame.contentWindow!;
      const cleanup = () => {
        frame.remove();
        urls.forEach((u) => URL.revokeObjectURL(u));
      };
      w.addEventListener('afterprint', () => setTimeout(cleanup, 100), { once: true });
      w.focus();
      w.print();
      // Some browsers never fire afterprint for iframes; clean up eventually.
      setTimeout(cleanup, 60_000);
      return true;
    } finally {
      overlay.remove();
      if (cancelled) urls.forEach((u) => URL.revokeObjectURL(u));
    }
  })();
  return { cancel: () => (cancelled = true), done };
}
