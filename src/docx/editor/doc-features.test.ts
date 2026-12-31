import { afterEach, describe, expect, it } from 'vitest';
import { PDFDocument } from 'pdf-lib';
import { unzipSync } from 'fflate';
import { FixedMeasurer } from '../layout';
import { readDocx, writeDocx } from '../io';
import { pythonDocxOpens, writeScratch } from '../io/test-util';
import { StyleResolver, applyOps, computeLabels, ensureList, getContainer, paragraphLength, paragraphText, paragraphs, plainText, sections, withoutDrawn, type Inline, type Paragraph, type WrapperInline } from '../model';
import { docWith, para, words } from '../layout/test-doc';
import * as A from './actions';
import { fragment, parseClipboard, serialize } from './clipboard';
import { DocxEditor } from './editor';
import { reviewDocx } from './test-fixtures';
import { commentRanges, countRevisions } from './revisions';
import { applySetup, readSetup } from './page-setup';
import { outline, countStats } from './nav-pane';
import { exportPdf } from '../render/pdf-export';
import { findQuote } from '../render/find';
import { OpcPackage } from '../../core/zip';
import type { EditorOptions } from '../../core/types';

function mount(): HTMLElement {
  const host = document.createElement('div');
  host.style.height = '800px';
  document.body.append(host);
  return host;
}

afterEach(() => {
  document.body.replaceChildren();
});

function editor(opts: EditorOptions = {}): DocxEditor {
  return new DocxEditor(mount(), { measurer: new FixedMeasurer(0.5), ...opts });
}

async function loaded(bytes: Uint8Array, opts: EditorOptions = {}): Promise<DocxEditor> {
  const ed = editor(opts);
  await ed.load(bytes);
  ed.engine!.layoutAll();
  return ed;
}

const bodyParas = (ed: DocxEditor): Paragraph[] => [...paragraphs(ed.doc!.body.blocks)];
const find = (ed: DocxEditor, text: string): Paragraph => bodyParas(ed).find((p) => paragraphText(p).includes(text))!;
const texts = (ed: DocxEditor, cls: string) => [...ed.host.querySelectorAll(cls)].map((el) => el.textContent);

async function tracking(): Promise<{ ed: DocxEditor; p: Paragraph; at: (text: string) => number; xml: () => Promise<string> }> {
  const ed = await loaded(reviewDocx(), { track: true, author: 'Shipthis' });
  const p = find(ed, 'Payment within');
  return { ed, p, at: (text) => paragraphText(p).indexOf(text), xml: async () => readDocx(await ed.save()).pkg.text('word/document.xml')! };
}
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

describe('tracked writes at a quote', () => {
  it('finds a quote as it reads: deleted text skipped, case, spacing, dashes and quote marks ignored', async () => {
    const ed = await loaded(reviewDocx());
    const doc = ed.doc!;
    const p = find(ed, 'carrier');
    const m = findQuote(doc, 'ships GOODS  quickly today')!;
    expect(m.para).toBe(p.id);
    expect(paragraphText(p).slice(m.from, m.to)).toMatch(/^ships goods.* quicklyslowly today$/);
    expect(findQuote(doc, 'goods slowly')).toBeNull();
    // The 1-based body paragraph picks among repeats; past the last one, the first match is taken.
    expect(findQuote(doc, 'with enough words', 20)!.para).toBe(bodyParas(ed)[19].id);
    expect(findQuote(doc, 'with enough words', 999)!.para).toBe(bodyParas(ed)[7].id);
    ed.setDocument(docWith([para('The “Carrier’s” non‑binding offer – 30 days')]));
    const q = findQuote(ed.doc!, `"carrier's" non-binding offer - 30`)!;
    expect(paragraphText(bodyParas(ed)[0]).slice(q.from, q.to)).toBe('“Carrier’s” non‑binding offer – 30');
    // A digit is the same digit in any script.
    ed.setDocument(docWith([para('خلال ٣٠ يوما, within ३० days')]));
    expect(findQuote(ed.doc!, 'خلال 30 يوما, within 30 days')).toMatchObject({ from: 0, to: 28 });
    // A letter stored as base + combining mark and its composed form find each other.
    ed.setDocument(docWith([para('Cafe\u0301 tariff, café duty')]));
    expect(findQuote(ed.doc!, 'café tariff, cafe\u0301 duty')).toEqual({ para: bodyParas(ed)[0].id, from: 0, to: 23 });
    // An edited paragraph is read again.
    ed.setSelection({ para: bodyParas(ed)[0].id, offset: 0 });
    A.typeText(ed, 'New ');
    expect(findQuote(ed.doc!, 'new café tariff')).toMatchObject({ from: 0 });
    ed.destroy();
  });

  it('replaces a quote as a tracked deletion and insertion by the author; undo, reject and accept give the right text', async () => {
    const ed = await loaded(reviewDocx());
    const p = find(ed, 'Payment within');
    expect(ed.suggest({ quote: 'payment within 30 days', text: 'Payment within 45 days', author: 'Shipthis & Co' })).toBe('replaced');
    expect(countRevisions(ed.doc!)).toBe(5);
    expect(plainText(p.inlines)).toContain('Payment within 45 days');
    expect(plainText(p.inlines)).not.toContain('30 days');
    const saved = await ed.save();
    writeScratch('review-suggested.docx', saved);
    const xml = readDocx(saved).pkg.text('word/document.xml')!;
    expect(xml).toMatch(
      /<w:del w:id="13" w:author="Shipthis &amp; Co" w:date="\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ"><w:r><w:delText>Payment within 30 days<\/w:delText><\/w:r><\/w:del><w:ins w:id="14" w:author="Shipthis &amp; Co" w:date="[^"]+"><w:r><w:t>Payment within 45 days<\/w:t><\/w:r><\/w:ins>/
    );
    expect(pythonDocxOpens(saved, 'review-suggested.docx')).not.toBe('');
    // The comment range around the replaced words is kept.
    expect(commentRanges(readDocx(saved)).has('1')).toBe(true);
    ed.undo();
    expect(countRevisions(ed.doc!)).toBe(3);
    expect(plainText(p.inlines)).toContain('Payment within 30 days');
    ed.redo();
    ed.review.resolveAll('reject');
    expect(paragraphText(p)).toContain('Payment within 30 days');
    ed.undo();
    ed.review.resolveAll('accept');
    expect(paragraphText(p)).toContain('Payment within 45 days');
    expect(paragraphText(p)).not.toContain('30 days');
    ed.destroy();
  });

  it('replaces across earlier tracked changes: their deletion stays theirs, their insertion is struck inside it', async () => {
    const ed = await loaded(reviewDocx());
    const p = find(ed, 'carrier');
    expect(ed.suggest({ quote: 'goods quickly today', text: 'cargo on time', author: 'Shipthis' })).toBe('replaced');
    expect(plainText(p.inlines)).toMatch(/ships cargo on time\.$/);
    const xml = readDocx(await ed.save()).pkg.text('word/document.xml')!;
    expect(xml).toContain('<w:ins w:id="10" w:author="Reviewer" w:date="2026-11-02T10:00:00Z"><w:del w:id="14" w:author="Shipthis"');
    expect(xml).toContain('<w:del w:id="11" w:author="Reviewer" w:date="2026-11-02T10:00:00Z"><w:r><w:delText>slowly</w:delText></w:r></w:del>');
    ed.review.resolveAll('reject');
    expect(paragraphText(p)).toMatch(/ships goods. slowly today\.$/);
    // A quote inside a hyperlink is changed inside it: the link is not split in two.
    expect(ed.suggest({ quote: 'Terms', text: 'Conditions', paragraph: 3, author: 'Shipthis' })).toBe('replaced');
    const linked = readDocx(await ed.save()).pkg.text('word/document.xml')!;
    expect(linked.match(/<w:hyperlink /g)!.length).toBe(1);
    expect(linked).toMatch(/<w:hyperlink w:anchor="_Toc2" w:history="1"><w:del [^>]+><w:r><w:delText>Terms<\/w:delText><\/w:r><\/w:del><w:ins [^>]+><w:r><w:t>Conditions<\/w:t><\/w:r><\/w:ins><w:r><w:tab\/>/);
    ed.destroy();
  });

  it('reads a quote through a field and writes the deleted field code as Word expects it', async () => {
    const pkg = OpcPackage.read(reviewDocx());
    const field =
      '<w:r><w:t xml:space="preserve">Payment within </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF days \\h </w:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>30</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> days</w:t></w:r>';
    pkg.setText('word/document.xml', pkg.text('word/document.xml')!.replace('<w:r><w:t>Payment within 30 days</w:t></w:r>', field));
    const ed = await loaded(pkg.write());
    expect(ed.suggest({ quote: 'Payment within 30 days', text: 'Payment within 45 days', author: 'Shipthis' })).toBe('replaced');
    const struck = readDocx(await ed.save()).pkg.text('word/document.xml')!;
    expect(struck).toContain('<w:delInstrText xml:space="preserve"> REF days \\h </w:delInstrText>');
    expect(struck).not.toContain('<w:instrText xml:space="preserve"> REF days');
    ed.review.resolveAll('reject');
    const kept = readDocx(await ed.save()).pkg.text('word/document.xml')!;
    expect(kept).toContain('<w:instrText xml:space="preserve"> REF days \\h </w:instrText>');
    expect(kept).not.toContain('w:delInstrText');
    ed.destroy();
  });

  it('marks quotes in a colour without writing to the file, and drops a mark whose quote is struck', async () => {
    const ed = await loaded(reviewDocx());
    const before = readDocx(await ed.save()).pkg.text('word/document.xml');
    ed.review.setMarks([
      { id: 'a', quote: 'payment within 30 days', color: 'red' },
      { id: 'b', quote: 'carrier', color: 'blue' },
      { id: 'c', quote: 'not in the file', color: 'green' },
    ]);
    const marks = (): HTMLElement[] => [...ed.host.querySelectorAll<HTMLElement>('.snx-docx-mark')];
    expect(marks().map((el) => el.style.getPropertyValue('--snx-mark'))).toEqual(['red', 'blue']);
    const caret = ed.sel!.focus;
    expect(ed.review.showMark('a')).toBe(true);
    expect(marks().map((el) => el.className)).toEqual(['snx-docx-mark active', 'snx-docx-mark dim']);
    expect(ed.sel!.focus).toEqual(caret);
    // A click that puts the caret in a mark names it; a click elsewhere, or a dragged selection, does not.
    const clicked: string[] = [];
    ed.review.onMarkClick = (id) => clicked.push(id);
    const p = find(ed, 'Payment within');
    const at = paragraphText(p).indexOf('within');
    for (const [from, to] of [[at, at], [0, at], [paragraphText(p).length, paragraphText(p).length]]) {
      ed.setSelection({ para: p.id, offset: from }, { para: p.id, offset: to });
      ed.host.querySelector<HTMLElement>('.snx-docx-page')!.click();
    }
    expect(clicked).toEqual(['a']);
    // A click on the background around the pages leaves the caret in the mark and names nothing.
    ed.setSelection({ para: p.id, offset: at });
    ed.view!.scroll.click();
    expect(clicked).toEqual(['a']);
    // A mark that is not in the file cannot be the strong one, so nothing is dimmed for it.
    expect(ed.review.showMark('c')).toBe(false);
    expect(marks().map((el) => el.className)).toEqual(['snx-docx-mark', 'snx-docx-mark']);
    expect(readDocx(await ed.save()).pkg.text('word/document.xml')).toBe(before);
    // Once the strong mark's quote is struck, or its mark is taken off the list, the others are no longer dimmed.
    ed.review.showMark('a');
    ed.suggest({ quote: 'Payment within 30 days', text: 'Payment within 45 days', author: 'Shipthis' });
    await new Promise((done) => setTimeout(done, 300));
    expect(marks().map((el) => el.style.getPropertyValue('--snx-mark'))).toEqual(['blue']);
    expect(marks().map((el) => el.className)).toEqual(['snx-docx-mark']);
    ed.review.showMark('b');
    ed.review.setMarks([{ id: 'd', quote: 'carrier', color: 'blue' }]);
    expect(marks().map((el) => el.className)).toEqual(['snx-docx-mark']);
    ed.destroy();
  });

  it('passes over a quote that stops inside a field, and strikes a field code under any prefix without touching its text', async () => {
    const pkg = OpcPackage.read(reviewDocx());
    const field =
      '<w:r><w:t xml:space="preserve">Payment within </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><x:instrText xml:space="preserve"> REF w:instrText \\h </x:instrText></w:r>' +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>30 days</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
    const xml = pkg.text('word/document.xml')!.replace('<w:r><w:t>Payment within 30 days</w:t></w:r>', field);
    pkg.setText('word/document.xml', xml.replace('<w:document ', '<w:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '));
    const ed = await loaded(pkg.write());
    expect(ed.suggest({ quote: 'within 30', text: 'within 45', author: 'Shipthis' })).toBe('not_found');
    expect(ed.suggest({ quote: 'within 30 days', text: 'within 45 days', author: 'Shipthis' })).toBe('replaced');
    expect(readDocx(await ed.save()).pkg.text('word/document.xml')!).toContain('<x:delInstrText xml:space="preserve"> REF w:instrText \\h </x:delInstrText>');
    ed.review.resolveAll('reject');
    expect(readDocx(await ed.save()).pkg.text('word/document.xml')!).toContain('<x:instrText xml:space="preserve"> REF w:instrText \\h </x:instrText>');
    ed.destroy();
  });

  it('finds a quote written without the hyphen that Word stores as an element, and strikes the element with it', async () => {
    const pkg = OpcPackage.read(reviewDocx());
    pkg.setText('word/document.xml', pkg.text('word/document.xml')!.replace('Payment within', 'Non</w:t><w:noBreakHyphen/><w:t xml:space="preserve">Payment within'));
    const ed = await loaded(pkg.write());
    expect(ed.suggest({ quote: 'NonPayment within 30 days', text: 'Late payment', author: 'Shipthis' })).toBe('replaced');
    const struck = readDocx(await ed.save()).pkg.text('word/document.xml')!;
    expect(struck).toMatch(/<w:del [^>]*><w:r><w:delText>Non<\/w:delText><\/w:r><w:r><w:noBreakHyphen\/><\/w:r><w:r><w:delText[^>]*>Payment within 30 days</);
    ed.review.resolveAll('reject');
    expect(readDocx(await ed.save()).pkg.text('word/document.xml')!).toContain('Non</w:t></w:r><w:r><w:noBreakHyphen/></w:r>');
    ed.destroy();
  });

  it('rejects a tracked formatting change on a hyphen element along with the text around it', async () => {
    const pkg = OpcPackage.read(reviewDocx());
    pkg.setText('word/document.xml', pkg.text('word/document.xml')!.replace('<w:t xml:space="preserve"> today.</w:t>', '<w:t xml:space="preserve"> to</w:t><w:noBreakHyphen/><w:t>day.</w:t>'));
    const ed = await loaded(pkg.write());
    expect(countRevisions(ed.doc!)).toBe(5);
    ed.review.resolveAll('reject');
    expect(countRevisions(ed.doc!)).toBe(0);
    const xml = readDocx(await ed.save()).pkg.text('word/document.xml')!;
    expect(xml).toContain('<w:r><w:noBreakHyphen/></w:r>');
    expect(xml).not.toContain('w:rPrChange');
    ed.destroy();
  });

  it('inserts after a quote, reports a quote that is gone, and refuses in view mode', async () => {
    const ed = await loaded(reviewDocx());
    const p = find(ed, 'Payment within');
    expect(ed.suggest({ quote: 'Payment within 30 days', text: 'of the invoice date', mode: 'insert_after', author: 'Shipthis' })).toBe('inserted');
    expect(plainText(p.inlines)).toContain('Payment within 30 days of the invoice date');
    expect(countRevisions(ed.doc!)).toBe(4);
    expect(ed.suggest({ quote: 'Payment within 90 days', text: 'x' })).toBe('not_found');
    expect(ed.showQuote('within 30 days of the invoice')).toBe(true);
    const [a, b] = ed.range()!;
    expect(plainText(p.inlines).slice(a.offset, b.offset)).toBe('within 30 days of the invoice');
    expect(ed.showQuote('no such words')).toBe(false);
    ed.setMode('view');
    expect(ed.suggest({ quote: 'Payment within 30 days', text: 'x' })).toBe('refused');
    expect(countRevisions(ed.doc!)).toBe(4);
    ed.destroy();
  });

  it('counts the ids already in the file whatever prefix, quote mark or spacing they are written with', () => {
    const pkg = OpcPackage.read(reviewDocx());
    expect(readDocx(pkg.write()).maxRevisionId).toBe(12);
    const xml = pkg.text('word/document.xml')!;
    pkg.setText('word/document.xml', xml.replace(/(<\/?)w:|xmlns:w=/g, (m, lt) => (lt ? lt + 'x:' : 'xmlns:x=')).replace(/ w:(\w+)="([^"]*)"/g, "\n\tx:$1 = '$2'"));
    expect(readDocx(pkg.write()).maxRevisionId).toBe(12);
    expect(readDocx(writeDocx(docWith([para('No ids here')]))).maxRevisionId).toBe(0);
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

describe('tracked typing inside a paragraph', () => {
  it('typed text grows one insertion, and Backspace takes our own text back without striking it', async () => {
    const { ed, p, at, xml } = await tracking();
    const before = countRevisions(ed.doc!);
    ed.setSelection({ para: p.id, offset: at('30') });
    for (const ch of 'about ') A.typeText(ed, ch);
    expect(paragraphText(p)).toContain('Payment within about 30 days');
    expect(countRevisions(ed.doc!)).toBe(before + 1);
    expect(await xml()).toMatch(/<w:ins w:id="\d+" w:author="Shipthis" w:date="[^"]+"><w:r><w:t xml:space="preserve">about <\/w:t><\/w:r><\/w:ins>/);
    // The caret moved into the middle of our insertion: it is one insertion still.
    ed.setSelection({ para: p.id, offset: at('bout') });
    A.typeText(ed, 'X');
    expect(paragraphText(p)).toContain('aXbout ');
    expect(countRevisions(ed.doc!)).toBe(before + 1);
    A.backspace(ed, false);
    for (let k = 0; k < 5; k++) A.del(ed, false);
    A.backspace(ed, false);
    expect(paragraphText(p)).toContain('Payment within 30 days');
    expect(countRevisions(ed.doc!)).toBe(before);
    expect(await xml()).not.toContain('w:author="Shipthis"');
    // An insertion from a file that quotes our name the other way is ours as well.
    const other = find(ed, 'The carrier');
    const theirs = other.inlines.find((i) => i.type === 'wrap' && i.tag === 'w:ins') as { before: string };
    theirs.before = `<w:ins w:id="10" w:author='Shipthis' w:date="2026-11-01T09:00:00Z">`;
    ed.setSelection({ para: other.id, offset: paragraphText(other).indexOf('quickly') + 7 });
    A.backspace(ed, false);
    expect(paragraphText(other)).toContain('quicklslowly');
    expect(countRevisions(ed.doc!)).toBe(before);
    ed.destroy();
  });

  it('Backspace and Delete strike the text and step over it; struck text is not struck twice', async () => {
    const { ed, p, at, xml } = await tracking();
    const before = countRevisions(ed.doc!);
    const end = at('30') + 2;
    ed.setSelection({ para: p.id, offset: end });
    A.backspace(ed, false);
    A.backspace(ed, false);
    expect(ed.sel!.focus.offset).toBe(end - 2);
    expect(paragraphText(p)).toContain('Payment within 30 days');
    A.del(ed, false);
    A.del(ed, false);
    expect(ed.sel!.focus.offset).toBe(end);
    A.del(ed, false);
    expect(ed.sel!.focus.offset).toBe(end + 1);
    const saved = await xml();
    // Three keystrokes that touch are one deletion, not three.
    expect(countRevisions(ed.doc!)).toBe(before + 1);
    expect(saved).toMatch(/<w:del w:id="\d+" w:author="Shipthis" w:date="[^"]+"><w:r><w:delText xml:space="preserve">30 <\/w:delText><\/w:r><\/w:del>/);
    expect(pythonDocxOpens(await ed.save(), 'tracked-typing.docx')).not.toBe('');
    ed.review.resolveAll('reject');
    expect(paragraphText(p)).toContain('Payment within 30 days');
    ed.undo();
    ed.review.resolveAll('accept');
    expect(paragraphText(p)).toContain('Payment within days');
    ed.destroy();
  });

  it('typing over a selection strikes it and inserts after it; across paragraphs each part is struck and none is merged', async () => {
    const { ed, p, at, xml } = await tracking();
    ed.setSelection({ para: p.id, offset: at('30') }, { para: p.id, offset: at('30') + 2 });
    A.typeText(ed, '45');
    expect(await xml()).toMatch(/<w:del [^>]+><w:r><w:delText>30<\/w:delText><\/w:r><\/w:del><w:ins [^>]+><w:r><w:t>45<\/w:t><\/w:r><\/w:ins>/);
    expect(ed.sel!.focus.offset).toBe(at('30') + 4);
    const count = bodyParas(ed).length;
    const heading = bodyParas(ed)[bodyParas(ed).indexOf(p) - 1];
    ed.setSelection({ para: heading.id, offset: 2 }, { para: p.id, offset: 7 });
    A.typeText(ed, 'Pay');
    expect(bodyParas(ed).length).toBe(count);
    ed.review.resolveAll('accept');
    expect(paragraphText(heading)).toBe('Te');
    // The typed text lands after the whole struck selection, as in Word.
    expect(paragraphText(p)).toMatch(/^Pay within 45 days/);
    ed.destroy();
  });

  it('Replace on a match that is already struck adds nothing; a struck simple field is written in the long form', async () => {
    const { ed, p, at, xml } = await tracking();
    const before = countRevisions(ed.doc!);
    ed.findPanel.set('30 days', '45 days');
    expect(ed.findPanel.replaceAll()).toBe(1);
    expect(ed.findPanel.replaceAll()).toBe(0);
    expect(countRevisions(ed.doc!)).toBe(before + 2);
    expect(paragraphText(p)).toContain('within 30 days45 days');
    ed.setSelection({ para: p.id, offset: at('Payment') });
    ed.doc!.trackAs = undefined;
    ed.tools.insertPageNumber('cursor', false);
    ed.doc!.trackAs = 'Shipthis';
    (p.inlines.find((i) => i.type === 'field') as { attrs?: string }).attrs = ' w:fldLock="true"';
    A.backspace(ed, false);
    const saved = await xml();
    expect(saved).not.toContain('w:fldSimple');
    expect(saved).toContain('<w:fldChar w:fldCharType="begin" w:fldLock="true"/>');
    expect(saved).toContain('w:delInstrText');
    expect(pythonDocxOpens(await ed.save(), 'tracked-field.docx')).not.toBe('');
    ed.destroy();
  });

  it('Enter, Tab and pasted paragraphs are lines and tabs inside one insertion; no paragraph is added', async () => {
    const { ed, p, at, xml } = await tracking();
    const before = countRevisions(ed.doc!);
    const count = bodyParas(ed).length;
    ed.setSelection({ para: p.id, offset: at('30') });
    A.enter(ed);
    A.typeText(ed, 'a');
    A.tab(ed, false);
    ed.input.pasteData({ text: 'first\r\nsecond', html: '<p><b>first</b></p><p>second</p>' });
    expect(bodyParas(ed).length).toBe(count);
    expect(countRevisions(ed.doc!)).toBe(before + 1);
    expect(await xml()).toMatch(
      /<w:ins [^>]+><w:r><w:br\/><\/w:r><w:r><w:t>a<\/w:t><\/w:r><w:r><w:tab\/><\/w:r><w:r><w:t>first<\/w:t><\/w:r><w:r><w:br\/><\/w:r><w:r><w:t>second<\/w:t><\/w:r><\/w:ins>/
    );
    expect(pythonDocxOpens(await ed.save(), 'tracked-lines.docx')).not.toBe('');
    ed.setSelection({ para: p.id, offset: at('second') });
    A.backspace(ed, false);
    expect(paragraphText(p)).toContain('a\tfirstsecond30');
    ed.destroy();
  });

  it('takes back an edit that would not show as a tracked change, and reports it', async () => {
    const { ed, p } = await tracking();
    // Written out from the model from the start, so two saves can be compared.
    ed.doc!.dirtyParts.add(ed.doc!.mainPart);
    const before = unzipSync(await ed.save());
    let refused = 0;
    ed.on('refused', () => refused++);
    ed.setSelection({ para: p.id, offset: 0 }, { para: p.id, offset: 7 });
    A.toggle(ed, 'b');
    A.toggleList(ed, 'bullet');
    A.insertTableAt(ed, 2, 2);
    await A.insertImageFile(ed, new Blob([PNG], { type: 'image/png' }));
    ed.input.pasteData({ html: '<img src="data:image/png;base64,AAAA">' });
    // Joining the paragraph to the one above, or to the one below.
    ed.setSelection({ para: p.id, offset: 0 });
    A.backspace(ed, false);
    ed.setSelection({ para: p.id, offset: paragraphLength(p) });
    A.del(ed, false);
    ed.tools.editHeaderFooter('header');
    ed.formatBar.openLinkDialog();
    expect(refused).toBe(9);
    // Nothing of the list, the picture or the header is left behind in the file either.
    expect(unzipSync(await ed.save())).toEqual(before);
    expect(ed.isDirty()).toBe(false);
    expect(ed.undoManager.canUndo()).toBe(false);
    ed.destroy();
  });

  it('with tracking off, typing and deleting are plain edits', async () => {
    const tracked = await loaded(reviewDocx(), { track: true, author: 'Shipthis' });
    editor().setDocument(tracked.doc!);
    expect(tracked.doc!.trackAs).toBeUndefined();
    const ed = await loaded(reviewDocx());
    const p = find(ed, 'Payment within');
    const before = countRevisions(ed.doc!);
    ed.setSelection({ para: p.id, offset: 3 });
    A.typeText(ed, 'x');
    A.backspace(ed, false);
    A.backspace(ed, false);
    expect(countRevisions(ed.doc!)).toBe(before);
    expect(paragraphText(p)).toMatch(/^Pament/);
    ed.destroy();
  });

  it('puts the text back exactly when an edit is refused, and keeps no refused picture', async () => {
    const { ed, p } = await tracking();
    const content = () => bodyParas(ed).map((x) => x.inlines);
    ed.relayout(applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines: [...p.inlines, { type: 'raw', xml: '<w:commentRangeEnd w:id="7"/>' }] }]).changes);
    const before = content();
    // The comment that ends with its paragraph stays there when the next one is not joined to it.
    ed.setSelection({ para: p.id, offset: paragraphLength(p) });
    A.del(ed, false);
    expect(content()).toEqual(before);
    // An insertion by someone else stays in one piece.
    const theirs = find(ed, 'quickly');
    ed.setSelection({ para: theirs.id, offset: paragraphText(theirs).indexOf('quickly') + 3 });
    A.insertBreak(ed, 'page');
    expect(content()).toEqual(before);
    A.insertTableAt(ed, 2, 2);
    expect(content()).toEqual(before);
    ed.setSelection({ para: theirs.id, offset: 0 }, { para: theirs.id, offset: paragraphText(theirs).indexOf('quickly') + 3 });
    A.insertLink(ed, 'https://example.com', 'here');
    expect(content()).toEqual(before);
    await A.insertImageFile(ed, new Blob([PNG], { type: 'image/png' }));
    expect(content()).toEqual(before);
    expect(ed.doc!.media.size).toBe(0);
    ed.destroy();
  });

  it('leaves the page alone when there is nothing to undo', async () => {
    const { ed, p } = await tracking();
    ed.review.setMarks([{ id: 'a', quote: 'Payment within 30 days', color: 'orange', change: { text: 'Payment within 60 days' } }]);
    const drawn = p.inlines;
    ed.undo();
    ed.redo();
    expect(p.inlines).toBe(drawn);
    ed.destroy();
  });

  it('shows the changes of others apart from the author\'s own, and all alike where nothing is tracked', async () => {
    const { ed, p } = await tracking();
    ed.setSelection({ para: p.id, offset: 0 });
    A.typeText(ed, 'Net');
    expect(texts(ed, '.snx-docx-theirs')).toEqual(['quickly', 'slowly']);
    expect(texts(ed, '.snx-docx-ins:not(.snx-docx-theirs)')).toEqual(['Net']);
    // A content control names no author of its own: in our insertion it is ours.
    const ins = p.inlines.find((i) => i.type === 'wrap' && i.tag === 'w:ins') as WrapperInline;
    const control: WrapperInline = { type: 'wrap', tag: 'w:sdt', before: '<w:sdt><w:sdtContent>', after: '</w:sdtContent></w:sdt>', children: ins.children };
    ed.relayout(applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines: [{ ...ins, children: [control] }] }]).changes);
    expect(texts(ed, '.snx-docx-ins:not(.snx-docx-theirs)')).toEqual(['Net']);
    ed.destroy();
    const plain = await loaded(reviewDocx());
    expect(texts(plain, '.snx-docx-ins, .snx-docx-del')).toEqual(['quickly', 'slowly']);
    expect(texts(plain, '.snx-docx-theirs')).toEqual([]);
    plain.destroy();
  });
});

describe('a change drawn for a mark', () => {
  const SIXTY = { id: 'a', quote: 'Payment within 30 days', color: 'orange', change: { text: 'Payment within 60 days' } };
  async function drawing() {
    const t = await tracking();
    // Written out from the model from the start, so two saves can be compared.
    t.ed.doc!.dirtyParts.add(t.ed.doc!.mainPart);
    return { ...t, reads: () => plainText(t.p.inlines) };
  }
  const pieces = (list: Inline[]): string[] =>
    list.flatMap((i) => {
      if (i.type !== 'wrap' && i.type !== 'hyperlink') return [];
      const sign = i.type === 'wrap' && i.drawn && { 'w:del': '-', 'w:ins': '+' }[i.tag];
      return sign ? [sign + paragraphText(i.children)] : pieces(i.children);
    });
  const hyperlink = (text: string, anchor = 'fees'): Inline => ({ type: 'hyperlink', anchor, attrs: '', children: para(text).inlines });
  const tracked = (tag: 'w:ins' | 'w:del', id: number, author: string, children: Inline[]): Inline =>
    ({ type: 'wrap', tag, before: `<${tag} w:id="${id}" w:author="${author}">`, after: `</${tag}>`, children });

  const LAW = 'This agreement is governed by the laws of Germany. The courts of Hamburg have exclusive jurisdiction.';
  it.each([
    [LAW, LAW.replace('Germany', 'England and Wales').replace('Hamburg', 'London'), ['-Germany.', '+England and Wales.', '-Hamburg', '+London']],
    // Words added or taken out alone, at either end too.
    ['The fee is due in 30 days.', 'The whole fee is due in 30 days.', ['+ whole']],
    ['The fee is due in 30 days.', 'Unless disputed, The fee is due in 30 days.', ['+Unless disputed, ']],
    ['The fee is due in 30 days.', 'The fee is due in 30 days. No set-off.', ['+ No set-off.']],
    ['The whole fee is due in 30 days.', 'The fee is due in 30 days.', ['- whole']],
    // A lone short word between two changes goes with them, and a new capital is a change where a quote mark is not.
    ['Pay the agent of the Buyer’s bank on time.', "Pay the broker or the Seller's bank on time.", ['-agent of the Buyer’s', "+broker or the Seller's"]],
    ['The customer’s goods are insured.', "The Customer's goods are insured.", ['-customer’s', "+Customer's"]],
    ['The Customer’s goods are insured to USD 100.', "The Customer's goods are insured to USD 200.", ['-100.', '+200.']],
    // Mostly rewritten: struck whole. The same words: nothing to draw.
    ["The Customer may end this on 7 days' notice.", "Either party may terminate on sixty days' notice.", null],
    ['The Customer’s goods are insured.', "The Customer's goods are insured.", []],
    ['Fees are due within ٣٠ days.', 'Fees are due within 30 days.', []],
    // The space between two new words is as they bring it.
    ['Fees are due in thirty working days of the invoice.', 'Fees are due in sixty\ncalendar days of the invoice.', ['-thirty working', '+sixty\ncalendar']],
  ])('strikes only the words that change: %s', async (was, now, want) => {
    const doc = docWith([para(`First. ${was} Last.`)]);
    doc.dirtyParts.add(doc.mainPart);
    const ed = await loaded(writeDocx(doc), { track: true, author: 'Shipthis' });
    ed.review.setMarks([{ id: 'a', quote: was, color: 'red', change: { text: now } }]);
    const p = find(ed, 'First.');
    expect(pieces(p.inlines)).toEqual(want ?? ['-' + was, '+' + now]);
    ed.review.setMarks([]);
    expect(p.inlines).toHaveLength(1);
    ed.destroy();
  });

  it('is its whole clause, though only some words are struck: highlighted, clicked and kept from typing as one', async () => {
    const { ed, p, at, reads } = await drawing();
    const [refused, clicked]: (string | undefined)[][] = [[], []];
    ed.on('refused', (e) => refused.push(e.id));
    ed.review.onMarkClick = (id) => clicked.push(id);
    // The second change is on words the first one keeps, so its clause is taken.
    ed.review.setMarks([SIXTY, { id: 'b', quote: 'Payment', color: 'red', change: { text: 'Settlement' } }]);
    expect(pieces(p.inlines)).toEqual(['-30', '+60']);
    ed.setSelection({ para: p.id, offset: at('Payment') + 3 });
    ed.host.querySelector<HTMLElement>('.snx-docx-page')!.click();
    A.typeText(ed, 'x');
    expect([refused, clicked]).toEqual([['a'], ['a']]);
    expect(reads()).toContain('Payment within 60 days');
    // Two marks of one id are both kept from typing.
    ed.review.setMarks([['30', '60'], ['days', 'weeks']].map(([quote, text]) => ({ ...SIXTY, quote, change: { text } })));
    ed.setSelection({ para: p.id, offset: at('60') + 1 });
    A.typeText(ed, 'x');
    expect(refused).toEqual(['a', 'a']);
    ed.destroy();
  });

  it('strikes the whole quote where it holds a change of someone else', async () => {
    const { ed } = await drawing();
    ed.review.setMarks([{ id: 'a', quote: 'quickly today.', color: 'red', change: { text: 'quickly tomorrow.' } }]);
    expect(pieces(find(ed, 'carrier').inlines)).toEqual(['-quickly', '- today.', '+quickly tomorrow.']);
    ed.destroy();
  });

  it('leaves whole what it cuts or strikes, and apart what only touches: insertions, links, a simple field', async () => {
    const { ed, p, xml } = await drawing();
    const ins = (id: number, author: string, text: string) => tracked('w:ins', id, author, para(text).inlines);
    const inlines: Inline[] = [
      ins(91, 'Shipthis', 'Terms. '), ins(92, 'Shipthis', 'Page '), { type: 'field', simple: true, instr: 'PAGE', props: {}, result: para('7').inlines },
      ...para(' names ').inlines, { type: 'hyperlink', anchor: 'none', attrs: '', children: [] }, { type: 'hyperlink', anchor: 'fees', attrs: '', children: [...para('the ').inlines, ins(93, 'Ben Finance', 'agreed fees ')] },
      hyperlink('in full and on time'), ...para('.').inlines,
    ];
    applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines }]);
    const [before, count] = [await xml(), countRevisions(ed.doc!)];
    const marks = [['7 names the agreed', '8 lists the usual'], ['in full and on time.', 'in part and on time.']].map(([quote, text]) => ({ id: quote, quote, color: 'red', change: { text } }));
    expect(ed.review.setMarks(marks)).toEqual([]);
    expect(pieces(p.inlines)).toEqual(['-\ufffc names ', '-the ', '-agreed', '+8 lists the usual', '-full', '+part']);
    expect([await xml(), countRevisions(ed.doc!)]).toEqual([before, count]);
    ed.review.setMarks([]);
    expect(p.inlines).toEqual(inlines);
    ed.destroy();
  });

  it('leaves a link and an own insertion whole when one types where drawing cut them', async () => {
    const { ed, p } = await drawing();
    const own = tracked('w:ins', 91, 'Shipthis', para('and all duties').inlines);
    const link = hyperlink('the agreed fees');
    const inlines = [...para('Pay ').inlines, link, ...para(' now ').inlines, own, ...para(' in full.').inlines];
    for (const [quote, word] of [['Pay the agreed', ' fees'], ['agreed fees now', 'agreed'], ['now and all', ' duties'], ['duties in full', 'duties']]) {
      ed.relayout(applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines }]).changes);
      const count = countRevisions(ed.doc!);
      ed.review.setMarks([{ id: 'a', quote, color: 'red', change: { text: 'Something else' } }]);
      ed.setSelection({ para: p.id, offset: paragraphText(p).indexOf(word) });
      A.typeText(ed, 'X');
      ed.review.setMarks([]);
      expect(paragraphText(p)).toBe('Pay the agreed fees now and all duties in full.'.replace(word, 'X' + word));
      expect(p.inlines.map((i) => i.type)).toEqual(['text', 'hyperlink', 'text', 'wrap', 'text']);
      expect(countRevisions(ed.doc!)).toBe(count + (quote.includes('agreed') ? 1 : 0));
    }
    // In a link in a content control as well, and formatted as the link is, not as the words drawn beside it.
    const blue = { ...link, children: [{ type: 'text', text: 'the agreed fees', props: { color: '0000FF' } }] } as Inline;
    const control: Inline = { type: 'wrap', tag: 'w:sdt', before: '<w:sdt><w:sdtContent>', after: '</w:sdtContent></w:sdt>', children: [...para('Pay ').inlines, blue] };
    ed.relayout(applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines: [control, ...para(' now').inlines] }]).changes);
    ed.review.setMarks([{ id: 'a', quote: 'agreed fees now', color: 'red', change: { text: 'Something else' } }]);
    ed.setSelection({ para: p.id, offset: 'Pay the '.length });
    A.typeText(ed, 'X');
    ed.review.setMarks([]);
    expect(p.inlines).toMatchObject([{ tag: 'w:sdt', children: [{}, { anchor: 'fees', children: [{ text: 'the ' }, { tag: 'w:ins', children: [{ text: 'X', props: { color: '0000FF' } }] }, { text: 'agreed fees' }] }] }, { text: ' now' }]);
    // After a whole link it stays outside, also where the drawn words begin there and cut another link.
    const other = hyperlink('all the duties', 'duties');
    ed.relayout(applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines: [link, other, ...para(' now').inlines] }]).changes);
    ed.review.setMarks([{ id: 'a', quote: 'all the duties now', color: 'red', change: { text: 'all no duties now' } }]);
    ed.setSelection({ para: p.id, offset: 'the agreed fees'.length });
    A.typeText(ed, 'X');
    ed.review.setMarks([]);
    expect(p.inlines.map((i) => ('children' in i ? plainText(i.children) : ''))).toEqual(['the agreed fees', 'X', 'all the duties', '']);
    ed.destroy();
  });

  it('is copied as the words one reads, and all else in the copy as it is', async () => {
    const { ed, p, at } = await drawing();
    const theirs = (tag: 'w:ins' | 'w:del', children: Inline[]) => tracked(tag, 91, 'Ben Finance', children);
    const page: Inline = { type: 'field', simple: true, instr: 'PAGE', props: {}, result: para('7').inlines };
    const later = theirs('w:del', para(' or later').inlines);
    ed.relayout(applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines: [...para('Pay ').inlines, hyperlink('the agreed fees'), theirs('w:ins', para(' soon').inlines), ...para(' in full, page ').inlines, page, later] }]).changes);
    ed.review.setMarks([['agreed fees soon', 'usual fees'], ['in full', 'in full and on time']].map(([quote, text]) => ({ id: quote, quote, color: 'red', change: { text } })));
    const copied = (from: number, to: number) => {
      const [start, end] = [{ para: p.id, offset: from }, { para: p.id, offset: to }];
      return parseClipboard(ed.doc!, start, serialize(ed.doc!, fragment(ed.doc!, { anchor: start, focus: end }))).flatMap((b) => (b.type === 'p' ? b.inlines : []));
    };
    expect(copied(0, paragraphLength(p))).toEqual([...para('Pay ').inlines, hyperlink('the '), ...para('usual fees in full and on time, page ').inlines, page, later]);
    expect(copied(at(' and on time'), at(' and on time') + 7)).toEqual(para(' and on').inlines);
    ed.review.setMarks([{ id: 'a', quote: 'Pay the agreed', color: 'red', change: { text: 'Settle the agreed' } }, { id: 'b', quote: 'in full', color: 'red', change: { text: 'No set-off.', mode: 'insert_after' } }]);
    expect(serialize(ed.doc!, bodyParas(ed)).json).not.toMatch(/"(drawn|cut)"/);
    // Two links to one place stay two when the words between are struck, also in someone's insertion.
    const inlines = [hyperlink('one'), ...para(', ').inlines, hyperlink('twoMORE'), ...para(' or ').inlines, theirs('w:ins', [hyperlink('three'), ...para(', ').inlines, hyperlink('fourMORE')])];
    ed.relayout(applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines }]).changes);
    ed.review.setMarks([', two', ', four'].map((quote) => ({ id: quote, quote, color: 'red', change: { text: '' } })));
    expect(copied(0, paragraphLength(p))).toEqual([hyperlink('one'), hyperlink('MORE'), ...para(' or ').inlines, theirs('w:ins', [hyperlink('three'), hyperlink('MORE')])]);
    ed.destroy();
  });

  it('leaves the caret at its word when the words drawn before it change, and through undo and redo', async () => {
    const doc = docWith([para('Pay in 30 days and keep a copy.')]);
    doc.dirtyParts.add(doc.mainPart);
    const ed = await loaded(writeDocx(doc), { track: true, author: 'Shipthis' });
    const [p] = bodyParas(ed);
    const note: Inline = { type: 'raw', xml: '<w:footnoteReference w:id="2"/>', inRun: true, props: {}, text: '10' };
    applyOps(ed.doc!, [{ op: 'setInlines', para: p.id, inlines: [...para('Pay in 30 days and').inlines, note, ...para(' keep a copy.').inlines] }]);
    const draw = (days: string) => ed.review.setMarks([{ id: 'a', quote: 'Pay in 30 days', color: 'red', change: { text: `Pay in ${days} days` } }]);
    ed.setSelection({ para: p.id, offset: paragraphText(p).indexOf('keep') });
    for (const step of [() => draw('sixty'), () => A.typeText(ed, 'always '), () => draw('5'), () => ed.undo(), () => ed.redo(), () => ed.review.setMarks([])]) {
      step();
      expect(paragraphText(p).slice(ed.sel!.focus.offset)).toBe('keep a copy.');
    }
    // Also inside the clause itself, before and after the words that differ.
    for (const word of ['Pay', 'days', 'and']) {
      ed.setSelection({ para: p.id, offset: paragraphText(p).indexOf(word) });
      for (const step of [() => draw('sixty'), () => draw('5'), () => ed.review.setMarks([])]) {
        step();
        expect(paragraphText(p).slice(ed.sel!.focus.offset)).toMatch(new RegExp(`^${word}`));
      }
    }
    // A selection stays one, here from the middle of the note's number, also when it is asked to accept and there is nothing.
    const [from, to] = ['0 always', ' a copy'].map((words) => ({ para: p.id, offset: paragraphText(p).indexOf(words) }));
    ed.setSelection(from, to);
    for (const step of [() => draw('sixty'), () => ed.review.setMarks([])]) {
      step();
      expect([ed.sel!.anchor, ed.sel!.focus].map((end) => paragraphText(p).slice(end.offset))).toEqual(['0 always keep a copy.', ' a copy.']);
    }
    // An added clause is not in the file: from there it goes to the end of the paragraph before, when the clause is drawn again or gone.
    const add = (...texts: string[]) => ed.review.setMarks(texts.map((text) => ({ id: text, quote: 'keep a copy', color: 'red', change: { text, mode: 'insert_after' as const } })));
    for (const step of [() => add('No set-off.', 'No waiver.'), () => ed.review.resolveAll('reject'), () => add()]) {
      add('No set-off.', 'No lien.');
      ed.setSelection({ para: bodyParas(ed)[2].id, offset: 3 });
      step();
      expect(ed.sel!.focus).toEqual({ para: p.id, offset: paragraphLength(p) });
    }
    expect(paragraphText(p)).toBe('Pay in 30 days and10 keep a copy.');
    // Nothing is left to reject, so nothing moves.
    draw('sixty');
    ed.setSelection({ para: p.id, offset: 5 }, { para: p.id, offset: 12 });
    const sel = ed.sel;
    expect([ed.review.resolveAll('reject'), ed.sel]).toEqual([false, sel]);
    ed.destroy();
  });

  it('reads as a tracked change on the page; the file, the undo list and the dirty flag know nothing of it', async () => {
    const { ed, p, at, reads, xml } = await drawing();
    const before = await xml();
    const inlines = p.inlines;
    expect(ed.review.setMarks([SIXTY, { id: 'b', quote: 'not in the file', color: 'red' }])).toEqual(['b']);
    expect(reads()).toContain('Payment within 60 days');
    expect(texts(ed, '.snx-docx-ins, .snx-docx-del')).toEqual(expect.arrayContaining(['30', '60']));
    expect(ed.isDirty()).toBe(false);
    expect(ed.undoManager.canUndo()).toBe(false);
    expect(await xml()).toBe(before);
    for (const format of ['txt', 'html']) expect(await ed.export(format)).not.toContain('60 days');
    expect(serialize(ed.doc!, [p]).json).not.toContain('"drawn"');
    // The struck word and the new one are both the mark, so a click in either names it.
    const clicked: string[] = [];
    ed.review.onMarkClick = (id) => clicked.push(id);
    for (const word of ['30', '60']) {
      ed.setSelection({ para: p.id, offset: at(word) });
      ed.host.querySelector<HTMLElement>('.snx-docx-page')!.click();
    }
    expect(clicked).toEqual(['a', 'a']);
    expect(ed.host.querySelectorAll('.snx-docx-mark').length).toBe(1);
    // The wording changes on the card, then the decision is taken back.
    const mark = { ...SIXTY, change: { text: 'Payment within 50 days' } };
    ed.review.setMarks([mark]);
    mark.change.text = 'Payment within 45 days';
    ed.review.setMarks([mark]);
    expect(reads()).toContain('Payment within 45 days');
    expect(reads()).not.toMatch(/50|60/);
    ed.review.setMarks([{ id: 'a', quote: SIXTY.quote, color: 'orange' }]);
    expect(p.inlines).toEqual(inlines);
    ed.destroy();
  });

  it('is not drawn for a mark without an id, as it could not be told from a real change', async () => {
    const { ed, xml } = await drawing();
    const before = await xml();
    expect(ed.review.setMarks([{ ...SIXTY, id: '' }])).toEqual([]);
    expect(await xml()).toBe(before);
    ed.destroy();
  });

  it('leaves a file nobody typed in as it was read', async () => {
    const { ed } = await tracking();
    const bytes = await ed.save();
    ed.review.setMarks([SIXTY]);
    expect(ed.doc!.dirtyParts.size).toBe(0);
    // Unpacked: the zip itself holds the time of the save.
    expect(unzipSync(await ed.save())).toEqual(unzipSync(bytes));
    // Two runs that look the same stay two where nothing is drawn.
    const runs = [...para('Pay ').inlines, ...para('now').inlines];
    expect(withoutDrawn(runs)).toBe(runs);
    ed.destroy();
  });

  it('keeps its words through Replace all, which counts what it replaced', async () => {
    const { ed, p } = await drawing();
    ed.review.setMarks([SIXTY]);
    ed.setSelection({ para: p.id, offset: paragraphLength(p) });
    A.typeText(ed, ' and Payment');
    ed.findPanel.set('Payment', 'Settlement');
    // The clause a change is drawn in keeps its own; only the second is text of the file alone.
    expect(ed.findPanel.replaceAll()).toBe(1);
    expect(paragraphText(p)).toMatch(/Payment within 3060 days.*and Settlement$/);
    ed.destroy();
  });

  it('puts a missing clause in its own paragraph after the quoted one, in its style, line breaks kept', async () => {
    const { ed, p, xml } = await drawing();
    const before = await xml();
    const count = bodyParas(ed).length;
    const at = bodyParas(ed).indexOf(p);
    const clause = (id: string, text: string) => ({ id, quote: 'Payment within 30 days', color: 'orange', change: { text, mode: 'insert_after' as const } });
    expect(ed.review.setMarks([clause('a', 'Late payment bears interest:\n4% a year.'), clause('b', 'No set-off.')])).toEqual([]);
    const added = bodyParas(ed).slice(at + 1, at + 3);
    expect(added.map((x) => paragraphText(x))).toEqual(['Late payment bears interest:\n4% a year.', 'No set-off.']);
    expect(added[0].props).toEqual(p.props);
    expect(await xml()).toBe(before);
    ed.review.setMarks([clause('b', 'No set-off.')]);
    expect(bodyParas(ed).length).toBe(count + 1);
    ed.review.setMarks([]);
    expect(bodyParas(ed).length).toBe(count);
    ed.destroy();
  });

  it('gives a missing clause the next number of the list, or none when it brings its own', async () => {
    const doc = docWith([para('Fees are due in 30 days.'), para('The law is German.')]);
    for (const p of paragraphs(doc.body.blocks)) p.props = { numPr: { numId: ensureList(doc.numbering, 'decimal'), ilvl: 0 } };
    doc.body.blocks.splice(1, 0, para('Not in the list.'));
    doc.dirtyParts.add(doc.mainPart);
    const ed = await loaded(writeDocx(doc), { track: true, author: 'Shipthis' });
    const clause = (id: string, text: string, numbered?: false) => ({ id, quote: 'Fees are due', color: 'orange', change: { text, mode: 'insert_after' as const, numbered } });
    ed.review.setMarks([clause('a', '7. Insurance', false), clause('b', 'No set-off.')]);
    const labels = computeLabels(ed.doc!, new StyleResolver(ed.doc!), ed.doc!.body.blocks);
    expect(bodyParas(ed).map((p) => [labels.get(p.id)?.text, paragraphText(p)])).toEqual([
      ['1.', 'Fees are due in 30 days.'], [undefined, '7. Insurance'], ['2.', 'No set-off.'], [undefined, 'Not in the list.'], ['3.', 'The law is German.'],
    ]);
    // The file has two numbered clauses, so its second is number 2 in an export.
    expect(await ed.export('html')).toContain('start="2"');
    ed.destroy();
  });

  it('keeps what is typed beside it: saved without the change, undone and redone with the change that stands now', async () => {
    const { ed, p, reads, xml } = await drawing();
    ed.review.setMarks([SIXTY]);
    ed.setSelection({ para: p.id, offset: paragraphLength(p) });
    A.typeText(ed, ' net');
    expect(ed.isDirty()).toBe(true);
    const saved = await xml();
    expect(saved).toContain('<w:t>Payment within 30 days</w:t>');
    expect(saved).toContain(' net</w:t>');
    expect(saved).not.toContain('60 days');
    ed.undo();
    expect(reads()).toContain('60 days');
    expect(reads()).not.toContain(' net');
    ed.review.setMarks([{ ...SIXTY, change: { text: 'Payment within 45 days' } }]);
    ed.redo();
    expect(reads()).toMatch(/Payment within 45 days.* net$/);
    expect(paragraphText(p)).not.toContain('60');
    ed.review.setMarks([]);
    ed.undo();
    expect(paragraphText(p)).toContain('Payment within 30 days');
    expect(paragraphText(p)).not.toMatch(/45|60|net/);
    expect(countRevisions(ed.doc!)).toBe(3);
    ed.destroy();
  });

  it('is not typed into or deleted: the whole edit is taken back and the mark is named', async () => {
    const { ed, p } = await drawing();
    const count = bodyParas(ed).length;
    const refused: (string | undefined)[] = [];
    ed.on('refused', (e) => refused.push(e.id));
    ed.review.setMarks([SIXTY, { id: 'b', quote: 'Payment within 30 days', color: 'red', change: { text: 'New clause', mode: 'insert_after' } }]);
    const text = paragraphText(p);
    const heading = bodyParas(ed)[bodyParas(ed).indexOf(p) - 1];
    const clause = bodyParas(ed)[bodyParas(ed).indexOf(p) + 1];
    const between = text.indexOf('60');
    for (const offset of [between + 1, between]) {
      ed.setSelection({ para: p.id, offset });
      A.typeText(ed, 'x');
    }
    ed.setSelection({ para: heading.id, offset: 2 }, { para: p.id, offset: between + 1 });
    A.backspace(ed, false);
    ed.setSelection({ para: clause.id, offset: 10 });
    A.typeText(ed, 'x');
    ed.setSelection({ para: clause.id, offset: 0 });
    A.backspace(ed, false);
    expect(refused).toEqual(['a', 'a', 'a', 'b', undefined]);
    expect(paragraphText(p)).toBe(text);
    expect(paragraphText(heading)).toBe('Terms');
    expect(paragraphText(clause)).toBe('New clause');
    expect(ed.isDirty()).toBe(false);
    // Joined to the paragraph before it for a moment, the clause is still only drawn.
    ed.review.setMarks([]);
    expect(bodyParas(ed)).toHaveLength(count);
    ed.destroy();
  });

  it('leaves other marks where they read; the second of two changes on the same words is not drawn', async () => {
    const { ed, reads } = await drawing();
    const missing = ed.review.setMarks([
      { id: 'a', quote: '30 days', color: 'red', change: { text: '60 days' } },
      { id: 'b', quote: 'Payment within 30 days', color: 'blue' },
      { id: 'c', quote: 'within 30', color: 'green', change: { text: 'under 40' } },
    ]);
    expect(missing).toEqual([]);
    expect(reads()).toContain('Payment within 60 days');
    expect(reads()).not.toContain('under 40');
    expect([...ed.host.querySelectorAll('.snx-docx-mark')].map((el) => el.className)).toEqual(['snx-docx-mark', 'snx-docx-mark', 'snx-docx-mark']);
    ed.destroy();
  });

  it('strikes text the author typed instead of taking it back, so nothing typed goes with it', async () => {
    const { ed, p, at, reads, xml } = await drawing();
    ed.setSelection({ para: p.id, offset: at('30') });
    A.typeText(ed, 'about ');
    const typed = await xml();
    ed.review.setMarks([{ ...SIXTY, quote: 'Payment within about 30 days' }]);
    expect(reads()).toContain('60 days');
    expect(reads()).not.toContain('about');
    expect(await xml()).toBe(typed);
    ed.review.setMarks([]);
    expect(reads()).toContain('Payment within about 30 days');
    ed.destroy();
  });

  it('is drawn in view mode too, and only where changes are tracked', async () => {
    const { ed, reads } = await drawing();
    ed.setMode('view');
    ed.review.setMarks([SIXTY]);
    expect(reads()).toContain('60 days');
    ed.destroy();
    const plain = await loaded(reviewDocx());
    expect(plain.review.setMarks([SIXTY])).toEqual([]);
    expect(plainText(find(plain, 'Payment within').inlines)).toContain('30 days');
    expect(plain.host.querySelectorAll('.snx-docx-mark').length).toBe(1);
    plain.destroy();
  });

  it('is not made part of the text by accept all or reject all', async () => {
    const { ed, reads } = await drawing();
    ed.review.setMarks([SIXTY]);
    ed.review.resolveAll('accept');
    expect(reads()).toContain('60 days');
    ed.review.setMarks([]);
    expect(reads()).toContain('Payment within 30 days');
    ed.undo();
    expect(countRevisions(ed.doc!)).toBe(3);
    ed.destroy();
  });
});

describe('a host with its own toolbar', () => {
  it('shows the pages alone, says which page is in view and turns to one', async () => {
    const ed = editor({ hideToolbar: true });
    const seen: { page: number; pages: number }[] = [];
    ed.on('page', (e) => seen.push(e));
    await ed.load(reviewDocx());
    ed.engine!.layoutAll();
    await new Promise((done) => setTimeout(done, 30));
    const pages = ed.engine!.pages.length;
    expect(pages).toBeGreaterThan(1);
    expect(seen.at(-1)).toEqual({ page: 1, pages });
    ed.goToPage(2);
    expect(seen.at(-1)).toEqual({ page: 2, pages });
    const told = seen.length;
    ed.view!.renderVisible();
    expect(seen.length).toBe(told);
    expect(ed.host.querySelector('.snx-toolbar, [data-testid="docx-status"]')).toBeNull();
    expect(ed.host.querySelector<HTMLElement>('[data-testid="docx-ruler"]')!.hidden).toBe(true);
    ed.destroy();
  });

  it('tells a late listener the page in view, also one that turns the page at once, and none of an earlier file', async () => {
    const ed = await loaded(reviewDocx(), { hideToolbar: true });
    await new Promise((done) => setTimeout(done, 30));
    const seen: number[] = [];
    ed.on('page', ({ page }) => {
      seen.push(page);
      if (page === 1) ed.goToPage(2);
    });
    expect(seen).toEqual([1, 2]);
    ed.setDocument(docWith(Array.from({ length: 400 }, () => para(words(60)))));
    const late: number[] = [];
    ed.on('page', ({ page }) => late.push(page));
    expect(late).toEqual([]);
    ed.destroy();
  });

  it('leaves the keys for saving and zooming to the host', async () => {
    const ed = editor({ hideToolbar: true });
    await ed.load(reviewDocx());
    const zoom = ed.getZoom();
    let saves = 0;
    ed.on('save', () => saves++);
    const taken = ['s', '=', '-', 'b'].filter((key) => {
      const e = new KeyboardEvent('keydown', { key, ctrlKey: true, bubbles: true, cancelable: true });
      return !ed.input.ta.dispatchEvent(e);
    });
    await new Promise((done) => setTimeout(done));
    expect([taken, saves, ed.getZoom()]).toEqual([['b'], 0, zoom]);
    ed.destroy();
  });
});
