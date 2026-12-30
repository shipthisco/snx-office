import { describe, expect, it } from 'vitest';
import { createEmptyDocument } from '../io/empty';
import { fixture } from '../io/test-util';
import { readDocx } from '../io/read-docx';
import { UndoManager } from '../../core/undo';
import { applyOps } from './ops';
import {
  applyRunProps, clearRunFormatting, deleteRange, insertBlocksAt, insertBreak, insertHyperlink, insertImage, insertText, makeUndoCommand,
  mergeParagraphs, resizeImage, runPropsInRange, setParagraphProps, splitParagraph, emptyParagraph, copyRange,
} from './edit';
import { deleteColumn, deleteRow, insertColumn, insertRow, insertTable, mergeCellsInRow } from './table-edit';
import { paragraphLength, paragraphText, propsAt, splitInlines } from './inlines';
import { paragraphs } from './document';
import type { DocxDocument, Inline, Paragraph, Table, TextRun } from './types';

function docWith(...texts: string[]): { doc: DocxDocument; ids: string[] } {
  const doc = createEmptyDocument();
  const first = doc.body.blocks[0] as Paragraph;
  insertText(doc, { para: first.id, offset: 0 }, texts[0] ?? '');
  const ids = [first.id];
  for (let i = 1; i < texts.length; i++) {
    const prev = ids[ids.length - 1];
    const r = splitParagraph(doc, { para: prev, offset: paragraphLength(doc.index.blocks.get(prev) as Paragraph) });
    insertText(doc, r.caret!, texts[i]);
    ids.push(r.caret!.para);
  }
  return { doc, ids };
}

const texts = (doc: DocxDocument): string[] => [...paragraphs(doc.body.blocks)].map((p) => paragraphText(p));
const para = (doc: DocxDocument, id: string): Paragraph => doc.index.blocks.get(id) as Paragraph;

/** Snapshot without ids/revs, to compare state before an edit and after its undo. */
function snap(doc: DocxDocument): string {
  return JSON.stringify(doc.body.blocks, (k, v) => (k === 'rev' ? undefined : v));
}

describe('text editing', () => {
  it('inserts text inheriting the formatting before the caret, and undoes', () => {
    const { doc, ids } = docWith('Hello world');
    applyRunProps(doc, { para: ids[0], offset: 0 }, { para: ids[0], offset: 5 }, { b: true });
    const before = snap(doc);
    const r = insertText(doc, { para: ids[0], offset: 5 }, '!!');
    expect(paragraphText(para(doc, ids[0]))).toBe('Hello!! world');
    const runs = para(doc, ids[0]).inlines as TextRun[];
    expect(runs[0]).toMatchObject({ text: 'Hello!!', props: { b: true } });
    expect(r.caret).toEqual({ para: ids[0], offset: 7 });
    applyOps(doc, r.inverse);
    expect(snap(doc)).toBe(before);
  });

  it('typing does not bump listVersion; structure changes do', () => {
    const { doc, ids } = docWith('abc');
    const lv = doc.listVersion;
    const v = doc.version;
    insertText(doc, { para: ids[0], offset: 1 }, 'x');
    expect(doc.listVersion).toBe(lv);
    expect(doc.version).toBe(v + 1);
    splitParagraph(doc, { para: ids[0], offset: 1 });
    expect(doc.listVersion).toBeGreaterThan(lv);
  });

  it('reports the changed root part and top-level index', () => {
    const { doc, ids } = docWith('a', 'b', 'c');
    const r = insertText(doc, { para: ids[2], offset: 1 }, 'z');
    expect(r.changes[0]).toMatchObject({ kind: 'text', ids: [ids[2]], root: 'word/document.xml', topIndex: 2 });
    expect(doc.dirtyParts.has('word/document.xml')).toBe(true);
  });

  it('deletes within a paragraph and across paragraphs (merging), undo restores', () => {
    const { doc, ids } = docWith('first line', 'middle', 'last line');
    const before = snap(doc);
    const r = deleteRange(doc, { para: ids[0], offset: 5 }, { para: ids[2], offset: 4 });
    expect(texts(doc)).toEqual(['first line']);
    expect(paragraphText(para(doc, ids[0]))).toBe('first line');
    expect(r.caret).toEqual({ para: ids[0], offset: 5 });
    expect(doc.index.blocks.has(ids[1])).toBe(false);
    applyOps(doc, r.inverse);
    expect(snap(doc)).toBe(before);
    expect(doc.index.blocks.get(ids[1])).toBeTruthy();
  });

  it('backspace at paragraph start = delete across the boundary', () => {
    const { doc, ids } = docWith('ab', 'cd');
    deleteRange(doc, { para: ids[1], offset: 0 }, { para: ids[0], offset: 2 });
    expect(texts(doc)).toEqual(['abcd']);
  });

  it('splits and merges paragraphs; Enter at the end of a heading gives Normal', () => {
    const { doc, ids } = docWith('Title text');
    setParagraphProps(doc, [ids[0]], { styleId: 'Heading1' });
    const mid = splitParagraph(doc, { para: ids[0], offset: 5 });
    expect(texts(doc)).toEqual(['Title', ' text']);
    expect(para(doc, mid.caret!.para).props.styleId).toBe('Heading1');
    const end = splitParagraph(doc, { para: mid.caret!.para, offset: 5 });
    expect(para(doc, end.caret!.para).props.styleId).toBe('Normal');
    const m = mergeParagraphs(doc, ids[0]);
    expect(texts(doc)).toEqual(['Title text', '']);
    expect(m.caret).toEqual({ para: ids[0], offset: 5 });
    applyOps(doc, m.inverse);
    expect(texts(doc)).toEqual(['Title', ' text', '']);
    expect(para(doc, mid.caret!.para).props.styleId).toBe('Heading1');
  });

  it('a section break travels with the paragraph mark on split and merge', () => {
    const { doc, ids } = docWith('one', 'two');
    const sect = { ...doc.finalSection, pgSz: { w: 15840, h: 12240, orient: 'landscape' as const } };
    applyOps(doc, [{ op: 'setSection', para: ids[0], section: sect }]);
    const r = splitParagraph(doc, { para: ids[0], offset: 1 });
    expect(para(doc, ids[0]).section).toBeUndefined();
    expect(para(doc, r.caret!.para).section).toBe(sect);
    applyOps(doc, r.inverse);
    expect(para(doc, ids[0]).section).toBe(sect);
  });

  it('inserts breaks, tabs, hyperlinks and images as atomic characters', () => {
    const { doc, ids } = docWith('ab');
    insertBreak(doc, { para: ids[0], offset: 1 }, 'tab');
    insertBreak(doc, { para: ids[0], offset: 2 }, 'page');
    insertHyperlink(doc, { para: ids[0], offset: 0 }, 'link', 'https://x.test/');
    const img = insertImage(doc, { para: ids[0], offset: 0 }, { bytes: new Uint8Array([1, 2, 3]), mime: 'image/png', cx: 100, cy: 50 });
    expect(paragraphText(para(doc, ids[0]))).toBe('￼linka\t\fb');
    expect(img.caret).toEqual({ para: ids[0], offset: 1 });
    expect(doc.media.size).toBe(1);
    resizeImage(doc, { para: ids[0], offset: 0 }, 200, 100);
    const im = para(doc, ids[0]).inlines[0];
    expect(im.type === 'image' && [im.cx, im.cy]).toEqual([200, 100]);
    // typing right after a link does not extend it
    insertText(doc, { para: ids[0], offset: 5 }, 'Z');
    const link = para(doc, ids[0]).inlines[1];
    expect(link.type === 'hyperlink' && paragraphText(link.children)).toBe('link');
  });

  it('pastes multiple blocks Word-style', () => {
    const { doc, ids } = docWith('HEAD|TAIL');
    const a = emptyParagraph();
    a.inlines = [{ type: 'text', props: {}, text: 'one' }];
    const b = emptyParagraph();
    b.inlines = [{ type: 'text', props: {}, text: 'two' }];
    const c = emptyParagraph();
    c.inlines = [{ type: 'text', props: {}, text: 'three' }];
    const before = snap(doc);
    const r = insertBlocksAt(doc, { para: ids[0], offset: 5 }, [a, b, c]);
    expect(texts(doc)).toEqual(['HEAD|one', 'two', 'threeTAIL']);
    expect(r.caret!.offset).toBe(5);
    applyOps(doc, r.inverse);
    expect(snap(doc)).toBe(before);
    const copied = copyRange(doc, { para: ids[0], offset: 2 }, { para: ids[0], offset: 6 });
    expect(paragraphText(copied[0] as Paragraph)).toBe('AD|T');
  });
});

describe('formatting', () => {
  it('applies run props over a range spanning paragraphs and runs, undo restores', () => {
    const { doc, ids } = docWith('alpha beta', 'gamma delta');
    const before = snap(doc);
    const r = applyRunProps(doc, { para: ids[0], offset: 6 }, { para: ids[1], offset: 5 }, { b: true, sz: 28 });
    const p0 = para(doc, ids[0]).inlines as TextRun[];
    expect(p0.map((x) => [x.text, !!x.props.b])).toEqual([['alpha ', false], ['beta', true]]);
    const p1 = para(doc, ids[1]).inlines as TextRun[];
    expect(p1.map((x) => [x.text, x.props.sz])).toEqual([['gamma', 28], [' delta', undefined]]);
    expect(runPropsInRange(doc, { para: ids[0], offset: 6 }, { para: ids[1], offset: 5 })).toMatchObject({ b: true, sz: 28 });
    expect(runPropsInRange(doc, { para: ids[0], offset: 0 }, { para: ids[1], offset: 5 }).b).toBeUndefined();
    applyOps(doc, r.inverse);
    expect(snap(doc)).toBe(before);
  });

  it('removing a prop with null merges runs back together', () => {
    const { doc, ids } = docWith('abcdef');
    applyRunProps(doc, { para: ids[0], offset: 2 }, { para: ids[0], offset: 4 }, { i: true });
    expect(para(doc, ids[0]).inlines.length).toBe(3);
    applyRunProps(doc, { para: ids[0], offset: 0 }, { para: ids[0], offset: 6 }, { i: null });
    expect(para(doc, ids[0]).inlines.length).toBe(1);
    clearRunFormatting(doc, { para: ids[0], offset: 0 }, { para: ids[0], offset: 6 });
    expect((para(doc, ids[0]).inlines[0] as TextRun).props).toEqual({});
  });

  it('sets paragraph props with an exact inverse', () => {
    const { doc, ids } = docWith('x');
    const r = setParagraphProps(doc, ids, { jc: 'center', ind: { left: 720 } });
    expect(para(doc, ids[0]).props).toMatchObject({ jc: 'center', ind: { left: 720 } });
    applyOps(doc, r.inverse);
    expect(para(doc, ids[0]).props.jc).toBeUndefined();
    expect(setParagraphProps(doc, ids, {}).inverse.length).toBe(0);
  });

  it('propsAt prefers formatting before the caret', () => {
    const list: Inline[] = [
      { type: 'text', props: { b: true }, text: 'ab' },
      { type: 'text', props: { i: true }, text: 'cd' },
    ];
    expect(propsAt(list, 2)).toEqual({ b: true });
    expect(propsAt(list, 0)).toEqual({ b: true });
    expect(propsAt(list, 3)).toEqual({ i: true });
    const [l, r] = splitInlines([{ type: 'hyperlink', url: 'u', children: list }], 3);
    expect(l[0].type === 'hyperlink' && paragraphText(l[0].children)).toBe('abc');
    expect(r[0].type === 'hyperlink' && paragraphText(r[0].children)).toBe('d');
  });
});

describe('tables', () => {
  it('inserts a table, rows and columns; deletes them; undo restores', () => {
    const { doc, ids } = docWith('before', 'after');
    const t = insertTable(doc, { para: ids[1], offset: 0 }, 2, 2);
    const table = doc.body.blocks[1] as Table;
    expect(table.type).toBe('tbl');
    expect(table.rows.length).toBe(2);
    expect(t.caret!.para).toBe(table.rows[0].cells[0].blocks[0].id);
    insertText(doc, t.caret!, 'A1');
    const before = snap(doc);
    const r1 = insertRow(doc, table.id, 0, 'below');
    expect(table.rows.length).toBe(3);
    const c1 = insertColumn(doc, table.id, 0, 'left');
    expect(table.grid.length).toBe(3);
    expect(table.rows.every((r) => r.cells.length === 3)).toBe(true);
    expect(paragraphText(table.rows[0].cells[1].blocks[0] as Paragraph)).toBe('A1');
    // the new cells are reachable through the index
    const newCellPara = table.rows[1].cells[0].blocks[0];
    expect(doc.index.parent.get(newCellPara.id)?.id).toBe(table.rows[1].cells[0].id);
    insertText(doc, { para: newCellPara.id, offset: 0 }, 'new');
    const d1 = deleteColumn(doc, table.id, 0);
    expect(table.rows.every((r) => r.cells.length === 2)).toBe(true);
    expect(doc.index.blocks.has(newCellPara.id)).toBe(false);
    const d2 = deleteRow(doc, table.id, 1);
    expect(table.rows.length).toBe(2);
    applyOps(doc, d2.inverse);
    applyOps(doc, d1.inverse);
    expect(doc.index.blocks.has(newCellPara.id)).toBe(true);
    applyOps(doc, [{ op: 'removeRange', para: newCellPara.id, from: 0, to: 3 }]);
    applyOps(doc, c1.inverse);
    applyOps(doc, r1.inverse);
    expect(snap(doc)).toBe(before);
  });

  it('column insert inside a horizontally merged cell widens the span', () => {
    const { doc, ids } = docWith('x');
    insertTable(doc, { para: ids[0], offset: 0 }, 2, 3);
    const table = doc.body.blocks.find((b): b is Table => b.type === 'tbl')!;
    mergeCellsInRow(doc, table.id, 0, 0, 1);
    expect(table.rows[0].cells.length).toBe(2);
    expect(table.rows[0].cells[0].props.gridSpan).toBe(2);
    insertColumn(doc, table.id, 0, 'right'); // inside the span (grid 1)
    expect(table.rows[0].cells[0].props.gridSpan).toBe(3);
    expect(table.rows[1].cells.length).toBe(4);
    deleteColumn(doc, table.id, 0);
    expect(table.rows[0].cells[0].props.gridSpan).toBe(2);
  });

  it('deleting the last row removes the table', () => {
    const { doc, ids } = docWith('x');
    insertTable(doc, { para: ids[0], offset: 0 }, 1, 2);
    const table = doc.body.blocks.find((b): b is Table => b.type === 'tbl')!;
    const r = deleteRow(doc, table.id, 0);
    expect(doc.body.blocks.some((b) => b.type === 'tbl')).toBe(false);
    applyOps(doc, r.inverse);
    expect(doc.body.blocks.some((b) => b.type === 'tbl')).toBe(true);
  });
});

describe('undo integration', () => {
  it('works with the core UndoManager (merge typing, undo, redo)', () => {
    const { doc, ids } = docWith('');
    let t = 0;
    const um = new UndoManager(100, 800, () => t);
    let changes = 0;
    const after = (): void => {
      changes++;
    };
    for (const ch of 'hello') {
      const off = paragraphLength(para(doc, ids[0]));
      um.push(makeUndoCommand(doc, insertText(doc, { para: ids[0], offset: off }, ch), after, { mergeKey: 'typing' }));
      t += 50;
    }
    t += 2000;
    um.push(makeUndoCommand(doc, applyRunProps(doc, { para: ids[0], offset: 0 }, { para: ids[0], offset: 5 }, { u: { val: 'single' } }), after));
    um.undo();
    expect((para(doc, ids[0]).inlines[0] as TextRun).props.u).toBeUndefined();
    um.undo();
    expect(paragraphText(para(doc, ids[0]))).toBe('');
    um.redo();
    expect(paragraphText(para(doc, ids[0]))).toBe('hello');
    um.redo();
    expect((para(doc, ids[0]).inlines[0] as TextRun).props.u?.val).toBe('single');
    expect(changes).toBe(12); // one callback per command: undo 1 + 5 typed, redo 5 typed + 1
  });

  it('knows the saved state by its last step, also once the limit has dropped steps', () => {
    const um = new UndoManager(2);
    const push = (n: number): void => {
      while (n--) um.push({ undo: () => undefined, redo: () => undefined });
    };
    push(3);
    while (um.undo());
    // The first step is still in the text and cannot be undone.
    expect(um.isSaved()).toBe(false);
    um.clear();
    push(1);
    um.markSaved();
    push(2);
    expect(um.isSaved()).toBe(false);
    while (um.undo());
    expect(um.isSaved()).toBe(true);
    um.clear();
    expect(um.isSaved()).toBe(true);
  });
});

describe('performance', () => {
  it('typing 2000 characters into a long paragraph of a large document is fast', () => {
    const doc = readDocx(fixture('invoice.docx'));
    const p = [...paragraphs(doc.body.blocks)].at(-1)!;
    const t0 = performance.now();
    for (let i = 0; i < 2000; i++) insertText(doc, { para: p.id, offset: 200 + i }, 'x');
    const per = (performance.now() - t0) / 2000;
    expect(paragraphText(p).slice(200, 210)).toBe('xxxxxxxxxx');
    expect(per).toBeLessThan(0.5); // ms per keystroke for the model op (layout budget is separate)
  });
});

describe('revisions', () => {
  it('an edit inside a table cell bumps the table revision', () => {
    const { doc, ids } = docWith('x');
    const r = insertTable(doc, { para: ids[0], offset: 0 }, 1, 1);
    const table = doc.body.blocks.find((b): b is Table => b.type === 'tbl')!;
    const rev = table.rev;
    insertText(doc, r.caret!, 'abc');
    expect(table.rev).toBeGreaterThan(rev);
    expect(insertText(doc, r.caret!, 'z').changes[0].topIndex).toBe(doc.body.blocks.indexOf(table));
  });
});
