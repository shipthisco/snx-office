/**
 * Print (and "export to PDF" through the browser's print dialog): lay out the whole document, render every page
 * into a hidden same-origin iframe at its physical size (one page per sheet), and print it.
 */
import type { LayoutEngine, PageLayout } from '../layout';
import { renderPageContent, type PageDomEnv } from './page-dom';

/** Build the printable HTML document for all pages into `d` (exported for tests). */
export function buildPrintDocument(d: Document, pages: PageLayout[], env: PageDomEnv, css: string, title: string): void {
  // One named @page rule per distinct paper size, so mixed orientations / sizes each print on their own sheet size.
  const sizes = new Map<string, string>();
  const nameOf = (p: PageLayout): string => {
    const key = `${(p.width / 96).toFixed(4)}in ${(p.height / 96).toFixed(4)}in`;
    let n = sizes.get(key);
    if (!n) sizes.set(key, (n = `snx-sz${sizes.size}`));
    return n;
  };
  const names = pages.map(nameOf);
  if (!pages.length) sizes.set('8.5000in 11.0000in', 'snx-sz0');
  d.open();
  d.write(`<!doctype html><html><head><meta charset="utf-8"><title></title></head><body></body></html>`);
  d.close();
  d.title = title;
  const style = d.createElement('style');
  const [firstSize] = sizes.keys();
  let rules = `@page{size:${firstSize};margin:0}`;
  for (const [size, name] of sizes) rules += `@page ${name}{size:${size};margin:0}`;
  style.textContent =
    css +
    rules +
    `html,body{margin:0;padding:0;background:#fff}` +
    `.snx-docx-print-page{position:relative;overflow:hidden;break-after:page;page-break-after:always}` +
    `.snx-docx-print-page:last-child{break-after:auto;page-break-after:auto}` +
    `*{-webkit-print-color-adjust:exact;print-color-adjust:exact}`;
  d.head.append(style);
  const frag = d.createDocumentFragment();
  pages.forEach((p, i) => {
    const pageEl = d.createElement('div');
    pageEl.className = 'snx-docx-print-page';
    pageEl.dataset['size'] = names[i];
    pageEl.style.cssText = `width:${p.width / 96}in;height:${p.height / 96}in;page:${names[i]};`;
    const inner = d.createElement('div');
    inner.className = 'snx-docx-content';
    // Layout px are CSS px (96/in), so the content maps 1:1 onto the physical page.
    pageEl.append(inner);
    renderPageContent(p, inner, env);
    frag.append(pageEl);
  });
  d.body.append(frag);
}

export function printDocument(engine: LayoutEngine, env: PageDomEnv, css: string, title: string): void {
  engine.layoutAll();
  const host = document.body;
  const frame = document.createElement('iframe');
  frame.setAttribute('aria-hidden', 'true');
  frame.dataset['testid'] = 'docx-print-frame';
  frame.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden';
  host.append(frame);
  const d = frame.contentDocument;
  const w = frame.contentWindow;
  if (!d || !w) {
    frame.remove();
    return;
  }
  buildPrintDocument(d, engine.pages, env, css, title);
  const cleanup = (): void => frame.remove();
  const imgs = Array.from(d.images);
  void Promise.all(imgs.map((im) => (im.complete ? Promise.resolve() : im.decode().catch(() => undefined)))).then(() => {
    w.addEventListener('afterprint', () => setTimeout(cleanup, 100), { once: true });
    w.focus();
    w.print();
    setTimeout(cleanup, 120_000);
  });
}
