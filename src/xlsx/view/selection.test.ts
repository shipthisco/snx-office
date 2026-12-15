import { describe, expect, it } from 'vitest';
import type { Range } from '../model';
import { MAX_ROW } from '../model';
import { cellSelection, cycleActive, extendCorner, extendTo, jumpEdge, moveTo, stepCell, type NavSheet } from './selection';

/** Grid helper: cells with values given as "r,c" keys. */
function nav(values: string[], opts: { hiddenRows?: number[]; merges?: Range[] } = {}): NavSheet {
  const set = new Set(values);
  const merges = opts.merges ?? [];
  let maxRow = -1;
  let maxCol = -1;
  for (const v of values) {
    const [r, c] = v.split(',').map(Number) as [number, number];
    maxRow = Math.max(maxRow, r);
    maxCol = Math.max(maxCol, c);
  }
  const find = (r: number, c: number) => merges.find((m) => r >= m.r1 && r <= m.r2 && c >= m.c1 && c <= m.c2);
  return {
    hasValue: (r, c) => set.has(`${r},${c}`),
    rowHidden: (r) => (opts.hiddenRows ?? []).includes(r),
    colHidden: () => false,
    mergeAt: find,
    expandMerges: (r) => {
      const out = { ...r };
      for (const m of merges) if (m.r1 <= out.r2 && m.r2 >= out.r1 && m.c1 <= out.c2 && m.c2 >= out.c1) {
        out.r1 = Math.min(out.r1, m.r1); out.c1 = Math.min(out.c1, m.c1); out.r2 = Math.max(out.r2, m.r2); out.c2 = Math.max(out.c2, m.c2);
      }
      return out;
    },
    maxRow,
    maxCol,
  };
}

describe('navigation', () => {
  it('Ctrl+arrow jumps to data edges like Excel', () => {
    // Column A: rows 0-4 filled, gap, rows 10-12 filled.
    const n = nav(['0,0', '1,0', '2,0', '3,0', '4,0', '10,0', '11,0', '12,0']);
    expect(jumpEdge(n, { row: 0, col: 0 }, 1, 0)).toEqual({ row: 4, col: 0 });
    expect(jumpEdge(n, { row: 4, col: 0 }, 1, 0)).toEqual({ row: 10, col: 0 });
    expect(jumpEdge(n, { row: 10, col: 0 }, 1, 0)).toEqual({ row: 12, col: 0 });
    expect(jumpEdge(n, { row: 12, col: 0 }, 1, 0)).toEqual({ row: MAX_ROW, col: 0 });
    expect(jumpEdge(n, { row: 12, col: 0 }, -1, 0)).toEqual({ row: 10, col: 0 });
    expect(jumpEdge(n, { row: 7, col: 0 }, -1, 0)).toEqual({ row: 4, col: 0 });
    expect(jumpEdge(n, { row: 3, col: 0 }, 0, -1)).toEqual({ row: 3, col: 0 });
  });

  it('arrows skip hidden rows and treat merges as one cell', () => {
    const n = nav([], { hiddenRows: [2, 3], merges: [{ r1: 5, c1: 1, r2: 6, c2: 2 }] });
    expect(stepCell(n, { row: 1, col: 0 }, 1, 0)).toEqual({ row: 4, col: 0 });
    expect(stepCell(n, { row: 4, col: 1 }, 1, 0)).toEqual({ row: 5, col: 1 });
    expect(stepCell(n, { row: 5, col: 1 }, 1, 0)).toEqual({ row: 7, col: 1 });
    expect(stepCell(n, { row: 5, col: 1 }, 0, 1)).toEqual({ row: 5, col: 3 });
    expect(stepCell(n, { row: 0, col: 0 }, -1, 0)).toEqual({ row: 0, col: 0 });
    expect(moveTo(n, { row: 6, col: 2 }).ranges[0]).toEqual({ r1: 5, c1: 1, r2: 6, c2: 2 });
  });

  it('Shift-extend grows from the anchor and expands over merges', () => {
    const n = nav([], { merges: [{ r1: 3, c1: 3, r2: 4, c2: 4 }] });
    let s = cellSelection(1, 1);
    s = extendTo(s, { row: 3, col: 3 }, n);
    expect(s.ranges[0]).toEqual({ r1: 1, c1: 1, r2: 4, c2: 4 });
    expect(s.active).toEqual({ row: 1, col: 1 });
    expect(extendCorner(s)).toEqual({ row: 4, col: 4 });
  });

  it('Tab/Enter cycle inside a selection', () => {
    const n = nav([]);
    let s = extendTo(cellSelection(0, 0), { row: 1, col: 1 });
    s = cycleActive(s, n, true, false)!;
    expect(s.active).toEqual({ row: 0, col: 1 });
    s = cycleActive(s, n, true, false)!;
    expect(s.active).toEqual({ row: 1, col: 0 });
    s = cycleActive(s, n, false, false)!;
    expect(s.active).toEqual({ row: 0, col: 1 });
    s = cycleActive(s, n, true, true)!;
    expect(s.active).toEqual({ row: 0, col: 0 });
    expect(cycleActive(cellSelection(2, 2), n, true, false)).toBeNull();
  });
});
