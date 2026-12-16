import { describe, expect, it } from 'vitest';
import { applyOps, paragraphText, paragraphs, StyleResolver, ensureList, type DocxDocument, type Paragraph, type EditResult } from '../model';
import { docWith, para, table, words } from '../layout/test-doc';
import * as C from './commands';
import { adjacentPara, docEnd, docStart, edgeParagraph, moveChar, moveWord, wordAt, wordStep } from './nav';
import { cloneBlocks, fragment, parseClipboard, serialize } from './clipboard';
import { resizeColumn, splitCell } from './table-ui';
import { buildIndex, mergeCellsInRow } from '../model';

const texts = (doc: DocxDocument): string[] => [...paragraphs(doc.body.blocks)].map((p) => paragraphText(p));
const snapshot = (doc: DocxDocument): string => JSON.stringify(doc.body.blocks, (k, v) => (k === 'rev' ? undefined : v));

/** Undo restores the exact model; redo restores the edited one. */
function roundTrip(doc: DocxDocument, before: string, r: EditResult): void {
  const after = snapshot(doc);
  const back = applyOps(doc, r.inverse);
  expect(snapshot(doc)).toBe(before);
  applyOps(doc, back.inverse);
  expect(snapshot(doc)).toBe(after);
}

describe('editing commands', () => {
  it('types over a selection spanning paragraphs and undoes exactly', () => {
    const a = para('Hello world');
    const b = para('Second line');
    const doc = docWith([a, b]);
    const before = snapshot(doc);
    const r = C.typeText(doc, { anchor: { para: a.id, offset: 6 }, focus: { para: b.id, offset: 7 } }, 'big ');
    expect(texts(doc)).toEqual(['Hello big line']);
    expect(r.caret).toEqual({ para: a.id, offset: 10 });
    roundTrip(doc, before, r);
  });

  it('typing uses pending formatting and the empty paragraph mark props', () => {
    const p = para('');
    p.props = { rPr: { b: true } };
    const doc = docWith([p]);
    C.typeText(doc, { anchor: { para: p.id, offset: 0 }, focus: { para: p.id, offset: 0 } }, 'Hi', { i: true });
    const run = doc.body.blocks[0].type === 'p' ? doc.body.blocks[0].inlines[0] : null;
    expect(run && run.type === 'text' && run.props).toEqual({ b: true, i: true });
  });

  it('backspace and delete: chars, words, merging paragraphs and skipping into tables', () => {
    const a = para('one two three');
    const b = para('four');
    const doc = docWith([a, b]);
    const res = new StyleResolver(doc);
    const at = (p: Paragraph, o: number): C.Sel => ({ anchor: { para: p.id, offset: o }, focus: { para: p.id, offset: o } });
    C.deleteBackward(doc, res, at(a, 13), true);
    expect(texts(doc)[0]).toBe('one two ');
    C.deleteBackward(doc, res, at(a, 8));
    expect(texts(doc)[0]).toBe('one two');
    const m = C.deleteBackward(doc, res, at(b, 0))!;
    expect(texts(doc)).toEqual(['one twofour']);
    expect(m.caret).toEqual({ para: a.id, offset: 7 });
    C.deleteForward(doc, at(a, 0), true);
    expect(texts(doc)).toEqual(['twofour']);
    const t = table([['x', 'y']]);
    const c = para('after');
    const doc2 = docWith([t, c]);
    const r2 = C.deleteBackward(doc2, new StyleResolver(doc2), at(c, 0))!;
    expect(r2.inverse.length).toBe(0);
    const lastCell = edgeParagraph([t], -1)!;
    expect(r2.caret).toEqual({ para: lastCell.id, offset: 1 });
  });

  it('enter continues lists, exits on an empty item, and headings are followed by Normal', () => {
    const doc = docWith([]);
    const numId = ensureList(doc.numbering, 'bullet');
    const li = para('item', { numPr: { numId, ilvl: 0 } });
    const h = para('Title', { styleId: 'Heading1' });
    doc.body.blocks = [li, h];
    buildIndex(doc);
    const res = new StyleResolver(doc);
    const r = C.enter(doc, res, { anchor: { para: li.id, offset: 4 }, focus: { para: li.id, offset: 4 } });
    const second = doc.body.blocks[1] as Paragraph;
    expect(second.props.numPr?.numId).toBe(numId);
    expect(r.caret).toEqual({ para: second.id, offset: 0 });
    // Enter on the empty item leaves the list.
    C.enter(doc, res, { anchor: r.caret!, focus: r.caret! });
    expect(res.paragraph((doc.body.blocks[1] as Paragraph).props).numId).toBeUndefined();
    expect(doc.body.blocks.length).toBe(3);
    const rh = C.enter(doc, res, { anchor: { para: h.id, offset: 5 }, focus: { para: h.id, offset: 5 } });
    const after = doc.index.blocks.get(rh.caret!.para) as Paragraph;
    expect(after.props.styleId).not.toBe('Heading1');
  });

  it('toggles bullets/numbering, changes level and indents', () => {
    const a = para('a');
    const b = para('b');
    const doc = docWith([a, b]);
    const res = new StyleResolver(doc);
    const sel = { anchor: { para: a.id, offset: 0 }, focus: { para: b.id, offset: 1 } };
    C.toggleList(doc, res, sel, 'decimal');
    expect(res.paragraph(a.props).numId).toBeTruthy();
    expect(res.paragraph(b.props).numId).toBe(res.paragraph(a.props).numId);
    C.indent(doc, res, sel, 1);
    expect(res.paragraph(b.props).ilvl).toBe(1);
    C.toggleList(doc, res, sel, 'decimal');
    expect(res.paragraph(a.props).numId).toBeUndefined();
    C.indent(doc, res, sel, 1);
    expect(a.props.ind?.left).toBe(720);
    C.indent(doc, res, sel, -1);
    expect(a.props.ind?.left).toBe(0);
  });

  it('replaces ranges keeping formatting and wraps a selection in a hyperlink', () => {
    const p = para('pay now', {}, { b: true });
    const doc = docWith([p]);
    const before = snapshot(doc);
    const r = C.replaceRange(doc, p.id, 0, 3, 'send');
    expect(texts(doc)).toEqual(['send now']);
    expect(p.inlines.every((i) => i.type !== 'text' || i.props.b)).toBe(true);
    roundTrip(doc, before, r);
    C.linkCmd(doc, { anchor: { para: p.id, offset: 5 }, focus: { para: p.id, offset: 8 } }, 'https://x.test', '');
    expect(p.inlines.some((i) => i.type === 'hyperlink' && i.url === 'https://x.test')).toBe(true);
    expect(texts(doc)).toEqual(['send now']);
  });
});


describe('navigation', () => {
  it('walks paragraphs through tables in document order and back', () => {
    const t = table([['a', 'b'], ['c', 'd']]);
    const p0 = para('start');
    const p1 = para('end');
    const doc = docWith([p0, t, p1]);
    const order: string[] = [];
    for (let p: Paragraph | undefined = p0; p; p = adjacentPara(doc, p.id, 1)) order.push(paragraphText(p));
    expect(order).toEqual(['start', 'a', 'b', 'c', 'd', 'end']);
    const back: string[] = [];
    for (let p: Paragraph | undefined = p1; p; p = adjacentPara(doc, p.id, -1)) back.push(paragraphText(p));
    expect(back).toEqual(['end', 'd', 'c', 'b', 'a', 'start']);
    expect(docStart(doc, p1.id)).toEqual({ para: p0.id, offset: 0 });
    expect(docEnd(doc, p0.id)).toEqual({ para: p1.id, offset: 3 });
    expect(moveChar(doc, { para: p0.id, offset: 5 }, 1).para).toBe(edgeParagraph([t], 1)!.id);
    expect(moveChar(doc, { para: p1.id, offset: 0 }, -1)).toEqual({ para: edgeParagraph([t], -1)!.id, offset: 1 });
  });

  it('steps by words and finds the word under a point', () => {
    const s = 'Hello, big world';
    expect(wordStep(s, 0, 1)).toBe(5);
    expect(wordStep(s, 5, 1)).toBe(7);
    expect(wordStep(s, 7, 1)).toBe(11);
    expect(wordStep(s, 16, -1)).toBe(11);
    expect(wordStep(s, 11, -1)).toBe(7);
    expect(wordAt(s, 8)).toEqual([7, 11]);
    expect(wordAt(s, 16)).toEqual([11, 16]);
    const p = para('ab cd');
    const doc = docWith([p]);
    expect(moveWord(doc, { para: p.id, offset: 0 }, 1)).toEqual({ para: p.id, offset: 3 });
  });
});

describe('clipboard and tables', () => {
  it('copies a fragment with a whole table and pastes it back with fresh ids', () => {
    const p0 = para('before text');
    const t = table([['a', 'b']]);
    const p1 = para('after text');
    const doc = docWith([p0, t, p1]);
    const frag = fragment(doc, { anchor: { para: p0.id, offset: 7 }, focus: { para: p1.id, offset: 5 } });
    expect(frag.map((b) => b.type)).toEqual(['p', 'tbl', 'p']);
    const data = serialize(doc, frag);
    expect(data.text).toContain('text');
    expect(data.html).toContain('<table');
    const blocks = parseClipboard(doc, { para: p0.id, offset: 0 }, { json: data.json });
    expect(blocks[1].type).toBe('tbl');
    expect(blocks[1].id).not.toBe(t.id);
    const html = parseClipboard(doc, { para: p0.id, offset: 0 }, { html: '<p><b>Bold</b> and <i>it</i></p><ul><li>x</li></ul>' });
    expect(html.length).toBe(2);
    const plain = parseClipboard(doc, { para: p0.id, offset: 0 }, { html: '<b>x</b>', text: 'a\nb' }, true);
    expect(plain.map((b) => (b.type === 'p' ? paragraphText(b) : ''))).toEqual(['a', 'b']);
    expect(cloneBlocks([t])[0].id).not.toBe(t.id);
  });

  it('merges and splits cells, and resizes columns keeping widths in sync', () => {
    const t = table([['a', 'b', 'c']], { widths: [2000, 2000, 2000] });
    const doc = docWith([t, para('')]);
    mergeCellsInRow(doc, t.id, 0, 0, 1);
    expect(t.rows[0].cells.length).toBe(2);
    expect(t.rows[0].cells[0].props.gridSpan).toBe(2);
    const before = snapshot(doc);
    const r = splitCell(doc, t.id, 0, 0);
    expect(t.rows[0].cells.length).toBe(3);
    expect(t.rows[0].cells[0].props.gridSpan).toBeUndefined();
    roundTrip(doc, before, r);
    applyOps(doc, applyOps(doc, r.inverse).inverse);
    resizeColumn(doc, t.id, 1, 500);
    expect(t.grid).toEqual([2500, 1500, 2000]);
    expect(t.rows[0].cells[1].props.w).toEqual({ w: 1500, type: 'dxa' });
    resizeColumn(doc, t.id, 1, -5000);
    expect(t.grid[0]).toBe(300);
    expect(words(1)).toBe('lorem');
  });
});
