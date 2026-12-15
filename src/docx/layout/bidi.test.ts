import { describe, expect, it } from 'vitest';
import { BC, resolveLevels, textClass, visualOrder } from './bidi';
import { docWith, engineFor, para } from './test-doc';
import { offsetAtX, xForOffset } from './positions';
import type { PlacedLine } from './types';

const AR = 'هذا نص عربي';

describe('bidi levels', () => {
  it('classifies and orders tokens like the UBA for simple mixed text', () => {
    expect(textClass('English')).toBe(BC.L);
    expect(textClass('عربي')).toBe(BC.AL);
    expect(textClass('שלום')).toBe(BC.R);
    expect(textClass('123')).toBe(BC.EN);
    // RTL paragraph: R N EN N L N R  →  numbers and Latin are LTR islands.
    const cls = [BC.AL, BC.N, BC.EN, BC.N, BC.L, BC.N, BC.AL];
    const lv = resolveLevels(cls, 1);
    expect(lv).toEqual([1, 1, 2, 1, 2, 1, 1]);
    expect(visualOrder(lv)).toEqual([6, 5, 4, 3, 2, 1, 0]);
    // LTR paragraph with an Arabic phrase: the phrase is reversed in place.
    const lv0 = resolveLevels([BC.L, BC.N, BC.AL, BC.N, BC.AL, BC.N, BC.L], 0);
    expect(lv0).toEqual([0, 0, 1, 1, 1, 0, 0]);
    expect(visualOrder(lv0)).toEqual([0, 1, 4, 3, 2, 5, 6]);
  });
});

describe('right-to-left paragraph layout', () => {
  it('right-aligns w:bidi paragraphs, orders mixed text visually and maps the caret both ways', () => {
    const p = para(`${AR} 123 English ${AR}`, { bidi: true });
    const doc = docWith([p]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const pl = engine.pages[0].lines[0] as PlacedLine;
    const line = pl.line;
    expect(line.bidi).toBe(1);
    const frags = line.frags.filter((f) => f.text.trim());
    const first = frags[0];
    const last = frags[frags.length - 1];
    expect(first.rtl).toBe(true);
    // The first logical word starts at the right margin; the last logical word ends left of it.
    const colW = engine.pages[0].right - engine.pages[0].left;
    expect(first.x + first.w).toBeCloseTo(colW, 0);
    expect(last.x).toBeLessThan(first.x);
    const num = frags.find((f) => f.text.includes('123'))!;
    const eng = frags.find((f) => f.text.includes('English'))!;
    expect(num.rtl).toBeFalsy();
    // Reading right to left: "123" comes before "English", so it sits to the right of it.
    expect(num.x).toBeGreaterThan(eng.x);
    // Caret at offset 0 is at the right edge; round trip x → offset.
    const m = engine.measurer;
    expect(xForOffset(m, pl, 0) - pl.x).toBeCloseTo(colW, 0);
    for (const off of [0, 2, 5, AR.length + 2, AR.length + 6]) {
      const x = xForOffset(m, pl, off);
      expect(offsetAtX(m, pl, x)).toBe(off);
    }
  });

  it('swaps left/right alignment and indents in bidi paragraphs (Word convention)', () => {
    const doc = docWith([para(AR, { bidi: true, jc: 'left', ind: { left: 1440 } }), para(AR, { bidi: true, jc: 'right' })]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const [a, b] = engine.pages[0].lines;
    const colW = engine.pages[0].right - engine.pages[0].left;
    const fa = a.line.frags[0];
    // jc=left in RTL = leading edge (right), indented 1in (96px) from the right.
    expect(fa.x + fa.w).toBeCloseTo(colW - 96, 0);
    expect(b.line.frags[0].x).toBeCloseTo(0, 0);
  });
});
