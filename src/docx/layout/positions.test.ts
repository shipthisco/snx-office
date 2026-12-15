import { describe, expect, it } from 'vitest';
import { docWith, engineFor, para, table, words } from './test-doc';
import type { Block, HeaderFooter, Paragraph } from '../model';
import { paragraphLength, registerContainer } from '../model';
import { caretRect, hitTest, selectionRects, findLine } from './positions';

const CH = (11 * 96) / 72 / 2;

describe('position mapping', () => {
  it('caret rects advance along a line and wrap to the next line', () => {
    const p = para(words(40));
    const e = engineFor(docWith([p]));
    e.layoutAll();
    const a = caretRect(e, { para: p.id, offset: 0 })!;
    const b = caretRect(e, { para: p.id, offset: 3 })!;
    expect(a.page).toBe(0);
    expect(a.x).toBeCloseTo(96, 1);
    expect(b.x - a.x).toBeCloseTo(3 * CH, 1);
    expect(b.y).toBe(a.y);
    const l1 = e.pages[0].lines[1].line;
    const c = caretRect(e, { para: p.id, offset: l1.start })!;
    expect(c.y).toBeGreaterThan(a.y);
    expect(c.x).toBeCloseTo(96, 1);
    expect(a.h).toBeGreaterThan(10);
  });

  it('hit testing round-trips with caret positions (body, table cells, later pages)', () => {
    const blocks: Block[] = [];
    for (let i = 0; i < 50; i++) blocks.push(para(`para ${i} ` + words(20)));
    const t = table([['alpha beta', 'gamma'], ['delta', 'epsilon zeta eta']]);
    blocks.splice(10, 0, t);
    const e = engineFor(docWith(blocks));
    e.layoutAll();
    const check = (p: Paragraph) => {
      const len = paragraphLength(p);
      for (let off = 0; off <= len; off += 3) {
        const r = caretRect(e, { para: p.id, offset: off })!;
        expect(r).not.toBeNull();
        const hit = hitTest(e, r.page, r.x + 0.1, r.y + r.h / 2)!;
        expect(hit.pos.para).toBe(p.id);
        // A position at a soft line end maps to the start of the next line (same x/y as off).
        const back = caretRect(e, hit.pos)!;
        expect(back.x).toBeCloseTo(r.x, 0);
        expect(back.y).toBeCloseTo(r.y, 0);
      }
    };
    check(blocks[0] as Paragraph);
    check(blocks[45] as Paragraph);
    for (const row of t.rows) for (const c of row.cells) check(c.blocks[0] as Paragraph);
    expect(findLine(e, { para: (blocks[45] as Paragraph).id, offset: 0 })!.page).toBeGreaterThan(0);
  });

  it('snaps points outside the text to the nearest line', () => {
    const p = para('hello world');
    const e = engineFor(docWith([p]));
    e.layoutAll();
    const right = hitTest(e, 0, 700, 100)!;
    expect(right.pos).toEqual({ para: p.id, offset: 11 });
    const left = hitTest(e, 0, 10, 100)!;
    expect(left.pos.offset).toBe(0);
    const below = hitTest(e, 0, 150, 900)!;
    expect(below.pos.para).toBe(p.id);
  });

  it('selection rects cover partial first/last lines and whole lines in between', () => {
    const p1 = para(words(40));
    const p2 = para(words(10));
    const e = engineFor(docWith([p1, p2]));
    e.layoutAll();
    const rects = selectionRects(e, { para: p2.id, offset: 5 }, { para: p1.id, offset: 6 });
    const lines1 = e.pages[0].lines.filter((l) => l.pl.para === p1).length;
    expect(rects.length).toBe(lines1 + 1);
    expect(rects[0].x).toBeCloseTo(96 + 6 * CH, 1);
    expect(rects[rects.length - 1].w).toBeCloseTo(5 * CH, 1);
    expect(selectionRects(e, { para: p1.id, offset: 3 }, { para: p1.id, offset: 3 })).toEqual([]);
  });

  it('maps header positions on a given page', () => {
    const doc = docWith([para('body')]);
    const hp = para('Header text');
    const hf: HeaderFooter = { id: 'word/header9.xml', kind: 'header', blocks: [hp] };
    doc.headerFooters.set(hf.id, hf);
    doc.finalSection.headers = { default: hf.id };
    registerContainer(doc.index, hf, hf.id);
    const e = engineFor(doc);
    e.layoutAll();
    const r = caretRect(e, { para: hp.id, offset: 2 }, 0)!;
    expect(r.y).toBeLessThan(e.pages[0].top);
    const hit = hitTest(e, 0, r.x, r.y + r.h / 2)!;
    expect(hit.part).toBe('header');
    expect(hit.partPath).toBe(hf.id);
    expect(hit.pos).toEqual({ para: hp.id, offset: 2 });
  });
});
