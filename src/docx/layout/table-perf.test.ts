import { describe, expect, it } from 'vitest';
import type { Table } from '../model';
import { insertText, splitParagraph, deleteRange, paragraphs, insertRow, deleteRow, deleteColumn, applyOps, type EditResult } from '../model';
import { words } from './test-doc';
import { docWith, engineFor, para, table } from './test-doc';
import type { LayoutEngine } from './engine';

function bigTable(rows: number, cols = 6): Table {
  const data: string[][] = [];
  for (let r = 0; r < rows; r++) data.push(Array.from({ length: cols }, (_, c) => `r${r}c${c}`));
  return table(data, { header: 1 });
}

/** A comparable summary of the laid-out pages: where each page starts and what text it shows. */
function summary(e: LayoutEngine): string[] {
  return e.pages.map((p) => `${p.start.flat}:${p.start.line}:${p.lines.length}:${p.decor.length}:` + p.lines.map((l) => l.pl.para.id + '@' + l.line.start + ',' + l.y.toFixed(1)).join(';'));
}

const median = (xs: number[]): number => [...xs].sort((a, b) => a - b)[xs.length >> 1];

describe('large table editing re-lays out only the edited row', () => {
  it('typing, Enter and row insertion stay cheap and match a fresh layout', () => {
    const t = bigTable(3000);
    const doc = docWith([para('Intro'), t, para('Outro')]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const pages = engine.pages.length;
    expect(pages).toBeGreaterThan(40);
    // Edit a cell around page 30.
    const target = t.rows[2000].cells[2].blocks[0];
    const ps = [...paragraphs([target])];
    const p = ps[0];
    const typing: number[] = [];
    for (let i = 0; i < 40; i++) {
      const r = insertText(doc, { para: p.id, offset: 0 }, 'x');
      const t0 = performance.now();
      engine.invalidate(r.changes);
      engine.ensureFlat(engine.flatOf(p.id));
      typing.push(performance.now() - t0);
    }
    const enter: number[] = [];
    for (let i = 0; i < 6; i++) {
      const r = splitParagraph(doc, { para: p.id, offset: 3 });
      const t0 = performance.now();
      engine.invalidate(r.changes);
      engine.ensureFlat(engine.flatOf(p.id));
      enter.push(performance.now() - t0);
      const r2 = deleteRange(doc, { para: p.id, offset: 3 }, r.caret!);
      engine.invalidate(r2.changes);
      engine.ensureFlat(engine.flatOf(p.id));
    }
    // Inserting a row moves every later page break (like Word); only the visible pages are laid out synchronously,
    // the rest continues in the background.
    const insPage = engine.pages.findIndex((pg) => pg.start.flat === 1 && pg.start.line > 1500);
    const ins: number[] = [];
    for (let i = 0; i < 6; i++) {
      const r = insertRow(doc, t.id, 1500, 'below');
      const t0 = performance.now();
      engine.invalidate(r.changes);
      engine.ensure(insPage + 2);
      ins.push(performance.now() - t0);
    }
    engine.layoutAll();
    // Reference: what every keystroke used to cost (lay out the whole table and re-paginate up to the edit).
    const full: number[] = [];
    for (let i = 0; i < 3; i++) {
      const t0 = performance.now();
      engineFor(doc).ensure(insPage + 2);
      full.push(performance.now() - t0);
    }
    const fresh = engineFor(doc);
    fresh.layoutAll();
    expect(summary(engine)).toEqual(summary(fresh));
    const ref = median(full);
    console.log(`table ${pages} pages: typing median ${median(typing).toFixed(2)} ms, enter ${median(enter).toFixed(2)} ms, insert row ${median(ins).toFixed(2)} ms, full relayout ${ref.toFixed(2)} ms`);
    // Relative to a full re-layout measured in the same run (robust against a loaded machine).
    expect(median(typing)).toBeLessThan(ref * 0.05);
    expect(median(enter)).toBeLessThan(ref * 0.25);
    expect(median(ins)).toBeLessThan(ref * 0.25);
  });
});

describe('incremental table layout matches a fresh layout', () => {
  it('after growing/shrinking rows, deleting rows/columns, cell props and undo', () => {
    const t = bigTable(400, 4);
    const doc = docWith([para('Intro'), t, para(words(80))]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const check = (r: EditResult): void => {
      engine.invalidate(r.changes);
      engine.ensure(5);
      engine.layoutAll();
      const fresh = engineFor(doc);
      fresh.layoutAll();
      expect(summary(engine)).toEqual(summary(fresh));
    };
    // A row at the top of page 2 grows to many lines, then shrinks back (it may fit on the previous page again).
    const p2 = engine.pages[1].start;
    const row = t.rows[p2.line];
    const cp = row.cells[1].blocks[0];
    const grow = insertText(doc, { para: cp.id, offset: 0 }, words(120) + ' ');
    check(grow);
    const back = applyOps(doc, grow.inverse);
    check({ inverse: back.inverse, changes: back.changes });
    check(deleteRow(doc, t.id, t.rows.length - 1));
    check(deleteRow(doc, t.id, 0));
    check(deleteColumn(doc, t.id, 3));
    const split = splitParagraph(doc, { para: t.rows[200].cells[0].blocks[0].id, offset: 2 });
    check(split);
    check(insertRow(doc, t.id, 10, 'above'));
  });
});
