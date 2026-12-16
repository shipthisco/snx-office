import { afterEach, describe, expect, it } from 'vitest';
import { PDFDocument } from 'pdf-lib';
import { FixedMeasurer } from '../layout';
import { readDocx, writeDocx } from '../io';
import { writeScratch } from '../io/test-util';
import { getContainer, paragraphText, paragraphs, plainText, sections, type Paragraph } from '../model';
import { docWith, para, words } from '../layout/test-doc';
import { DocxEditor } from './editor';
import { reviewDocx } from './test-fixtures';
import { commentRanges, countRevisions } from './revisions';
import { applySetup, readSetup } from './page-setup';
import { outline, countStats } from './nav-pane';
import { exportPdf } from '../render/pdf-export';

function mount(): HTMLElement {
  const host = document.createElement('div');
  host.style.height = '800px';
  document.body.append(host);
  return host;
}

afterEach(() => {
  document.body.replaceChildren();
});

function editor(): DocxEditor {
  return new DocxEditor(mount(), { measurer: new FixedMeasurer(0.5) });
}

async function loaded(bytes: Uint8Array): Promise<DocxEditor> {
  const ed = editor();
  await ed.load(bytes);
  ed.engine!.layoutAll();
  return ed;
}

const bodyParas = (ed: DocxEditor): Paragraph[] => [...paragraphs(ed.doc!.body.blocks)];
const find = (ed: DocxEditor, text: string): Paragraph => bodyParas(ed).find((p) => paragraphText(p).includes(text))!;
// 1x1 white PNG.
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8/x8AAwMB/axD8C4AAAAASUVORK5CYII='), (c) => c.charCodeAt(0));

describe('comments', () => {
  it('reads comments with replies, highlights ranges and shows balloons in a right margin; keeps them on save', async () => {
    const bytes = reviewDocx();
    writeScratch('review.docx', bytes);
    const ed = await loaded(bytes);
    const doc = ed.doc!;
    expect(doc.comments!.map((c) => [c.id, c.author, c.parent])).toEqual([['0', 'Ana Ops', undefined], ['1', 'Ben Finance', undefined], ['2', 'Ana Ops', '1']]);
    const ranges = commentRanges(doc);
    const intro = find(ed, 'carrier');
    expect(ranges.get('0')).toEqual({ from: { para: intro.id, offset: 4 }, to: { para: intro.id, offset: 11 } });
    // Balloons (reply inside its parent) and range highlights on the first page.
    const balloons = ed.host.querySelectorAll('[data-testid="docx-comment"]');
    expect(balloons.length).toBe(2);
    expect(balloons[1].textContent).toContain('Should be 45 days.');
    expect(balloons[1].textContent).toContain('Agreed.');
    expect(ed.host.querySelectorAll('.snx-docx-cmt-range').length).toBe(2);
    // Pages leave room for the balloons on the right.
    const page = ed.host.querySelector('[data-page="0"]') as HTMLElement;
    const layer = ed.view!.layer;
    expect(parseFloat(layer.style.width) - (parseFloat(page.style.left) + parseFloat(page.style.width))).toBeGreaterThan(250);
    // Clicking a balloon selects the commented text.
    (balloons[0] as HTMLElement).click();
    expect(ed.range()).toEqual([{ para: intro.id, offset: 4 }, { para: intro.id, offset: 11 }]);
    // Hide / show.
    ed.review.toggle(false);
    expect(ed.host.querySelectorAll('[data-testid="docx-comment"]').length).toBe(0);
    ed.review.toggle(true);
    // Editing before a comment keeps its anchor; save keeps comments.xml and the markers.
    ed.setSelection({ para: intro.id, offset: 0 });
    ed.input.ta.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'X', bubbles: true, cancelable: true }));
    const out = await ed.save();
    writeScratch('review-saved.docx', out);
    const re = readDocx(out);
    expect(re.comments!.length).toBe(3);
    expect(re.pkg.text('word/comments.xml')).toBe(doc.pkg.text('word/comments.xml'));
    expect(commentRanges(re).get('0')!.from.offset).toBe(5);
    ed.destroy();
  });
});

describe('tracked changes', () => {
  it('renders insertions/deletions, accepts all and rejects all as one undo step each', async () => {
    const ed = await loaded(reviewDocx());
    const p = find(ed, 'carrier');
    expect(countRevisions(ed.doc!)).toBe(3);
    const html = ed.host.querySelector('[data-page="0"]')!.innerHTML;
    expect(html).toContain('snx-docx-ins');
    expect(html).toContain('snx-docx-del');
    const before = plainText(p.inlines);
    expect(ed.review.resolveAll('accept')).toBe(true);
    expect(countRevisions(ed.doc!)).toBe(0);
    expect(paragraphText(p)).toContain('quickly');
    expect(paragraphText(p)).not.toContain('slowly');
    const bold = p.inlines.find((i) => i.type === 'text' && i.text.includes('today'));
    expect(bold && bold.type === 'text' && bold.props.b).toBe(true);
    ed.undo();
    expect(countRevisions(ed.doc!)).toBe(3);
    expect(plainText(p.inlines)).toBe(before);
    expect(ed.review.resolveAll('reject')).toBe(true);
    expect(paragraphText(p)).toContain('slowly');
    expect(paragraphText(p)).not.toContain('quickly');
    const unb = p.inlines.find((i) => i.type === 'text' && i.text.includes('today'));
    expect(unb && unb.type === 'text' && !unb.props.b).toBe(true);
    // Saved without revision markup.
    const rejected = await ed.save();
    writeScratch('review-rejected.docx', rejected);
    const re = readDocx(rejected);
    expect(re.pkg.text('word/document.xml')).not.toMatch(/<w:(ins|del|rPrChange) /);
    ed.destroy();
  });
});

describe('footnotes, TOC fields', () => {
  it('shows reference marks, renders the notes at the bottom of the page and the cached TOC result', async () => {
    const ed = await loaded(reviewDocx());
    const page = ed.engine!.pages[0];
    expect(page.notes).toBeDefined();
    expect(page.notes!.flow.lines.length).toBe(2);
    // The body text stops above the notes.
    const lastBodyLine = page.lines[page.lines.length - 1];
    expect(lastBodyLine.y + lastBodyLine.line.height).toBeLessThanOrEqual(page.notes!.y + 0.01);
    const dom = ed.host.querySelector('[data-page="0"] .snx-docx-notes')!;
    expect(dom.textContent).toContain('Incoterms 2020 apply.');
    expect(dom.textContent).toContain('From the invoice date.');
    const text = ed.host.querySelector('[data-page="0"]')!.textContent!;
    expect(text).toContain('Introduction');
    expect(text).toContain('Terms');
    // Mark '1' follows "ships goods".
    expect(paragraphText(find(ed, 'ships goods'))).toContain('goods1');
    ed.destroy();
  });
});

describe('page setup, headers/footers, page numbers', () => {
  it('changes paper size, orientation, margins and different-first-page as one undo step', async () => {
    const ed = await loaded(writeDocx(docWith(Array.from({ length: 30 }, () => para(words(80)))), { force: true }));
    const pages0 = ed.engine!.pages.length;
    ed.setSelection({ para: bodyParas(ed)[0].id, offset: 0 });
    const s = readSetup(sections(ed.doc!)[0].section);
    expect(s.paper).toBe('letter');
    applySetup(ed, { ...s, paper: 'a4', landscape: true, margins: { top: 720, bottom: 720, left: 720, right: 720 }, titlePg: true }, true);
    ed.engine!.layoutAll();
    const sec = sections(ed.doc!)[0].section;
    expect(sec.pgSz).toEqual({ w: 16838, h: 11906, orient: 'landscape' });
    expect(sec.pgMar!.left).toBe(720);
    expect(sec.titlePg).toBe(true);
    expect(ed.engine!.pages[0].width).toBeCloseTo(16838 / 15, 1);
    expect(ed.engine!.pages.length).toBeLessThan(pages0);
    ed.undo();
    ed.engine!.layoutAll();
    expect(sections(ed.doc!)[0].section.pgSz).toEqual({ w: 12240, h: 15840 });
    expect(ed.engine!.pages.length).toBe(pages0);
    ed.redo();
    const re = readDocx(await ed.save());
    expect(re.finalSection.pgSz).toEqual({ w: 16838, h: 11906, orient: 'landscape' });
    expect(re.finalSection.titlePg).toBe(true);
    ed.destroy();
  });

  it('page setup dialog applies through its form', async () => {
    const ed = await loaded(writeDocx(docWith([para('Hello')]), { force: true }));
    (ed.toolbar.get('page-setup') as HTMLButtonElement).click();
    const dlg = ed.host.querySelector('[data-testid="docx-page-setup"]')!;
    (dlg.querySelector('[data-testid="docx-ps-paper"]') as HTMLSelectElement).value = 'legal';
    (dlg.querySelector('[data-testid="docx-ps-ok"]') as HTMLButtonElement).click();
    expect(ed.host.querySelector('[data-testid="docx-page-setup"]')).toBeNull();
    expect(sections(ed.doc!)[0].section.pgSz).toEqual({ w: 12240, h: 20160 });
    ed.destroy();
  });

  it('creates a header by command, edits it, inserts page numbers in a new footer, and saves them', async () => {
    const ed = await loaded(writeDocx(docWith(Array.from({ length: 30 }, () => para(words(80)))), { force: true }));
    expect(ed.engine!.pages.length).toBeGreaterThan(1);
    ed.tools.editHeaderFooter('header');
    const hdrPart = ed.engine!.pages[0].header!.part;
    expect(ed.doc!.index.parent.get(ed.sel!.focus.para)!.id).toBe(hdrPart);
    ed.input.ta.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'Acme', bubbles: true, cancelable: true }));
    ed.engine!.layoutAll();
    expect(ed.host.querySelector('[data-page="0"] .snx-docx-hf')!.textContent).toContain('Acme');
    // Escape returns to the body.
    ed.input.ta.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true }));
    expect(ed.doc!.index.parent.get(ed.sel!.focus.para)).toBe(ed.doc!.body);
    ed.tools.insertPageNumber('footer', true);
    ed.engine!.layoutAll();
    const p1 = ed.engine!.pages[1];
    expect(p1.footer).toBeDefined();
    expect(p1.hasPageFields).toBe(true);
    ed.view!.scrollToPage(1);
    const total = ed.engine!.pages.length;
    expect(ed.host.querySelector('[data-page="1"]')!.textContent).toContain(`Page 2 of ${total}`);
    const ftr = getContainer(ed.doc!, p1.footer!.part).blocks[0] as Paragraph;
    expect(ftr.props.jc).toBe('center');
    // One undo removes the page numbers (and the footer reference).
    ed.undo();
    ed.engine!.layoutAll();
    expect(ed.engine!.pages[1].footer).toBeUndefined();
    ed.redo();
    const out = await ed.save();
    const re = readDocx(out);
    const hdr = [...re.headerFooters.values()].find((x) => x.kind === 'header')!;
    expect(plainText((hdr.blocks[0] as Paragraph).inlines)).toBe('Acme');
    const ftrXml = re.pkg.text([...re.headerFooters.values()].find((x) => x.kind === 'footer')!.id)!;
    expect(ftrXml).toContain('PAGE');
    expect(ftrXml).toContain('NUMPAGES');
    writeScratch('header-footer.docx', out);
    ed.destroy();
  });
});

describe('links and margins', () => {
  it('Ctrl/Cmd+click on a TOC entry (internal link) jumps to its bookmark', async () => {
    const ed = await loaded(reviewDocx());
    const span = [...ed.host.querySelectorAll<HTMLElement>('[data-page="0"] [data-href]')].find((s) => s.dataset['href'] === '#_Toc2')!;
    expect(span).toBeDefined();
    span.dispatchEvent(new MouseEvent('click', { bubbles: true, ctrlKey: true, metaKey: true }));
    expect(ed.sel!.focus).toEqual({ para: bodyParas(ed).find((p) => paragraphText(p) === 'Terms')!.id, offset: 0 });
    ed.destroy();
  });

  it('double click in the top margin of a page without a header creates and enters one', async () => {
    const ed = await loaded(writeDocx(docWith([para('Body')]), { force: true }));
    expect(ed.engine!.pages[0].header).toBeUndefined();
    const at = ed.view!.pageToClient(0, 200, 30)!;
    const pageEl = ed.host.querySelector('[data-page="0"] .snx-docx-content')!;
    pageEl.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, detail: 2, button: 0, clientX: at.x, clientY: at.y }));
    expect(ed.engine!.pages[0].header).toBeDefined();
    expect(ed.doc!.index.parent.get(ed.sel!.focus.para)!.id).toBe(ed.engine!.pages[0].header!.part);
    ed.destroy();
  });
});

describe('navigation pane, word count, ruler', () => {
  it('lists headings and jumps to them', async () => {
    const ed = await loaded(reviewDocx());
    expect(outline(ed.doc!, ed.engine!.resolver).map((h) => [h.level, h.text])).toEqual([[0, 'Contents'], [0, 'Introduction'], [1, 'Terms']]);
    ed.navPane.toggle(true);
    const items = ed.host.querySelectorAll<HTMLButtonElement>('[data-testid="docx-nav-item"]');
    expect(items.length).toBe(3);
    items[2].click();
    expect(ed.sel!.focus).toEqual({ para: bodyParas(ed).find((p) => paragraphText(p) === 'Terms')!.id, offset: 0 });
    expect(ed.root.classList.contains('snx-docx-navopen')).toBe(true);
    ed.navPane.toggle(false);
    expect(ed.root.classList.contains('snx-docx-navopen')).toBe(false);
    ed.destroy();
  });

  it('counts words, characters, paragraphs and pages (document and selection)', async () => {
    const ed = await loaded(writeDocx(docWith([para('One two three'), para(''), para('four five')]), { force: true }));
    const c = countStats(ed, false);
    expect(c).toMatchObject({ pages: 1, words: 5, chars: 22, charsNoSpaces: 19, paragraphs: 2 });
    const ps = bodyParas(ed);
    ed.setSelection({ para: ps[0].id, offset: 4 }, { para: ps[0].id, offset: 13 });
    expect(countStats(ed, true)).toMatchObject({ words: 2, chars: 9 });
    (ed.toolbar.get('word-count') as HTMLButtonElement).click();
    expect(ed.host.querySelector('[data-testid="docx-wc-words"]')!.textContent).toBe('2');
    ed.destroy();
  });

  it('dragging the ruler left-indent marker indents the paragraph (undoable)', async () => {
    const ed = await loaded(writeDocx(docWith([para('Indent me please')]), { force: true }));
    const p = bodyParas(ed)[0];
    ed.setSelection({ para: p.id, offset: 2 });
    ed.ruler.update();
    const mk = ed.host.querySelector('[data-testid="docx-ruler-left"]') as HTMLElement;
    mk.dispatchEvent(new MouseEvent('mousedown', { clientX: 100, button: 0, bubbles: true }));
    document.dispatchEvent(new MouseEvent('mousemove', { clientX: 148, bubbles: true }));
    document.dispatchEvent(new MouseEvent('mouseup', { clientX: 148, bubbles: true }));
    expect(p.props.ind?.left).toBe(720); // 48px = 0.5in, snapped to 1/16in
    ed.undo();
    expect(p.props.ind?.left).toBeUndefined();
    const first = ed.host.querySelector('[data-testid="docx-ruler-first"]') as HTMLElement;
    first.dispatchEvent(new MouseEvent('mousedown', { clientX: 100, button: 0, bubbles: true }));
    document.dispatchEvent(new MouseEvent('mousemove', { clientX: 124, bubbles: true }));
    document.dispatchEvent(new MouseEvent('mouseup', { clientX: 124, bubbles: true }));
    expect(p.props.ind?.firstLine).toBe(360);
    ed.destroy();
  });
});

describe('export', () => {
  it('exports HTML and builds a PDF with one page per laid-out page', async () => {
    const ed = await loaded(reviewDocx());
    const html = (await ed.export('html')) as string;
    expect(html).toContain('Introduction');
    const n = ed.engine!.pages.length;
    let progress = 0;
    const pdf = await exportPdf(ed.engine!, ed.images!, { rasterize: async () => ({ bytes: PNG, png: true }), onProgress: (d) => (progress = d) });
    const back = await PDFDocument.load(pdf);
    expect(back.getPageCount()).toBe(n);
    expect(progress).toBe(n);
    const { width, height } = back.getPage(0).getSize();
    expect(width).toBeCloseTo(612, 0);
    expect(height).toBeCloseTo(792, 0);
    ed.destroy();
  });
});
