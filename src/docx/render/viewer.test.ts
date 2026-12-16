import { afterEach, describe, expect, it } from 'vitest';
import { DocxViewer } from './viewer';
import { FixedMeasurer } from '../layout';
import { fixture } from '../io/test-util';
import { readDocx } from '../io';
import { insertText, paragraphs } from '../model';
import { buildPrintDocument } from './print';
import { ImageStore } from './images';
import { createDocxEditor } from '../index';

function mount(): HTMLElement {
  const host = document.createElement('div');
  host.style.height = '800px';
  document.body.append(host);
  return host;
}

afterEach(() => {
  document.body.replaceChildren();
});

describe('DocxViewer', () => {
  it('loads invoice.docx and renders virtualized pages with header, lists, table and status', async () => {
    const host = mount();
    const v = new DocxViewer(host, { measurer: new FixedMeasurer(0.5), fileName: 'invoice.docx' });
    let ready = false;
    v.on('ready', () => (ready = true));
    await v.load(fixture('invoice.docx'));
    expect(ready).toBe(true);
    v.engine!.layoutAll();
    const pages = host.querySelectorAll('[data-testid="docx-page"]');
    expect(pages.length).toBe(v.engine!.pages.length);
    expect(pages.length).toBeGreaterThanOrEqual(2);
    expect(pages[0].getAttribute('data-page')).toBe('0');
    const first = pages[0] as HTMLElement;
    const text = first.textContent ?? '';
    expect(text).toContain('Commercial Invoice');
    expect(text).toContain('Confidential'); // footer
    expect(text).toContain('•');
    expect(text).toContain('Steel pipes');
    expect(first.querySelector('img.snx-docx-img, .snx-docx-img-missing')).not.toBeNull();
    // Far pages are placeholders without content.
    const last = pages[pages.length - 1] as HTMLElement;
    if (pages.length > 4) expect(last.querySelector('.snx-docx-line')).toBeNull();
    expect(host.querySelector('[data-testid="docx-status-page"]')!.textContent).toMatch(/Page 1 of \d+/);
    await new Promise((r) => setTimeout(r, 10));
    expect(host.querySelector('[data-testid="docx-status-words"]')!.textContent).toMatch(/\d+ words/);
    expect(host.querySelector('[data-testid="docx-scroll"]')).not.toBeNull();
    v.destroy();
    expect(host.children.length).toBe(0);
  });

  it('finds text, highlights matches on rendered pages and steps through them', async () => {
    const host = mount();
    const v = new DocxViewer(host, { measurer: new FixedMeasurer(0.5) });
    await v.load(fixture('invoice.docx'));
    const n = v.find('payment');
    expect(n).toBeGreaterThanOrEqual(40);
    expect(v.find('payment', { caseSensitive: true })).toBe(0);
    expect(v.find('Payment', { caseSensitive: true, wholeWord: true })).toBe(n);
    expect(host.querySelectorAll('.snx-docx-hl').length).toBeGreaterThan(0);
    expect(host.querySelector('.snx-docx-hl.current')).not.toBeNull();
    expect(host.querySelector('[data-testid="docx-find-count"]')!.textContent).toBe(`1 / ${n}`);
    v.findStep(1);
    expect(host.querySelector('[data-testid="docx-find-count"]')!.textContent).toBe(`2 / ${n}`);
    v.findStep(-1);
    v.findStep(-1);
    expect(host.querySelector('[data-testid="docx-find-count"]')!.textContent).toBe(`${n} / ${n}`);
    expect(v.find('')).toBe(0);
    expect(host.querySelectorAll('.snx-docx-hl').length).toBe(0);
    v.destroy();
  });

  it('zooms, relayouts after a model edit and saves a docx that reopens', async () => {
    const host = mount();
    const v = createDocxEditor(host, { fileName: 'x.docx' }) as DocxViewer;
    // createDocxEditor uses the default measurer; in jsdom there is no canvas, so it falls back to fixed widths.
    await v.load(fixture('invoice.docx'));
    v.setZoom(1.5);
    expect(v.getZoom()).toBe(1.5);
    expect((host.querySelector('.snx-docx-layer') as HTMLElement).style.transform).toBe('scale(1.5)');
    const doc = v.doc!;
    const p = [...paragraphs(doc.body.blocks)][1];
    const r = insertText(doc, { para: p.id, offset: 0 }, 'EDITED ');
    v.relayout(r.changes);
    expect(host.querySelector('[data-page="0"]')!.textContent).toContain('EDITED Invoice number');
    const bytes = await v.save();
    const again = readDocx(bytes);
    expect([...paragraphs(again.body.blocks)][1].inlines.some((i) => i.type === 'text' && i.text.startsWith('EDITED'))).toBe(true);
    expect(typeof (await v.export!('html'))).toBe('string');
    v.setMode('view');
    expect(host.dataset['mode']).toBe('view');
    v.destroy();
  });

  it('builds a print document with every page at physical size', () => {
    const doc = readDocx(fixture('invoice.docx'));
    const host = mount();
    const v = new DocxViewer(host, { measurer: new FixedMeasurer(0.5) });
    v.setDocument(doc);
    v.engine!.layoutAll();
    const iframe = document.createElement('iframe');
    document.body.append(iframe);
    const d = iframe.contentDocument!;
    buildPrintDocument(d, v.engine!.pages, { images: new ImageStore(doc), numPages: () => v.engine!.pages.length, sectionPages: () => 1 }, '', 'invoice');
    const pages = d.querySelectorAll('.snx-docx-print-page');
    expect(pages.length).toBe(v.engine!.pages.length);
    expect((pages[0] as HTMLElement).style.width).toBe('8.5in');
    expect(d.body.textContent).toContain('Commercial Invoice');
    v.destroy();
  });
});

describe('page fields and incremental repaint', () => {
  it('substitutes PAGE / NUMPAGES in footers and reuses unchanged line DOM after an edit', async () => {
    const { docWith, para, words } = await import('../layout/test-doc');
    const { registerContainer } = await import('../model');
    const blocks = [];
    for (let i = 0; i < 90; i++) blocks.push(para(`P${i} ` + words(25)));
    const doc = docWith(blocks);
    const field = (instr: string) => ({ type: 'field' as const, simple: true, instr, props: {}, result: [{ type: 'text' as const, props: {}, text: '1' }] });
    const fp = { ...para(''), inlines: [{ type: 'text' as const, props: {}, text: 'Page ' }, field('PAGE'), { type: 'text' as const, props: {}, text: ' of ' }, field('NUMPAGES')] };
    const footer = { id: 'word/footer9.xml', kind: 'footer' as const, blocks: [fp] };
    doc.headerFooters.set(footer.id, footer);
    doc.finalSection.footers = { default: footer.id };
    registerContainer(doc.index, footer, footer.id);
    const host = mount();
    const v = new DocxViewer(host, { measurer: new FixedMeasurer(0.5) });
    v.setDocument(doc);
    v.engine!.layoutAll();
    v.view!.sync(0);
    const n = v.engine!.pages.length;
    expect(n).toBeGreaterThan(2);
    const footerText = (i: number) => host.querySelector(`[data-page="${i}"] [data-part="footer"]`)!.textContent;
    expect(footerText(0)).toBe(`Page 1 of ${n}`);
    expect(footerText(1)).toBe(`Page 2 of ${n}`);
    const lineEls = Array.from(host.querySelectorAll('[data-page="0"] .snx-docx-content > .snx-docx-line'));
    // Edit the first paragraph: later lines on the page keep their DOM nodes.
    const { insertText } = await import('../model');
    const r = insertText(doc, { para: blocks[0].id, offset: 0 }, 'X');
    v.relayout(r.changes);
    const after = Array.from(host.querySelectorAll('[data-page="0"] .snx-docx-content > .snx-docx-line'));
    expect(after[0]).not.toBe(lineEls[0]);
    expect(after[after.length - 1]).toBe(lineEls[lineEls.length - 1]);
    expect(after[0].textContent!.startsWith('XP0')).toBe(true);
    v.destroy();
  });
});
