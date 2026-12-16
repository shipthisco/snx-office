import { describe, expect, it, beforeAll } from 'vitest';
import { createEmptyWorkbook, MAX_COL, MAX_ROW } from '../model';
import { readXlsx } from '../io';
import { fixture } from '../io/testUtil';
import { computeStats, computeStatsAsync } from './stats';
import { fitGeneral } from './cellCache';
import { editText, resolveAddress } from './text';
import { SheetView } from './sheetView';
import { sheetToPrintHtml } from './print';

/** jsdom has no canvas: a recording no-op 2D context with a fixed-advance measureText. */
function stubCanvas(): void {
  const proto = HTMLCanvasElement.prototype as unknown as { getContext: () => unknown };
  proto.getContext = function () {
    const target: Record<string, unknown> = { font: '10px x', measureText: (t: string) => ({ width: t.length * 7 }) };
    return new Proxy(target, {
      get: (o, k: string) => (k in o ? o[k] : () => undefined),
      set: (o, k: string, v) => ((o[k] = v), true),
    });
  };
}

describe('selection stats', () => {
  it('sums, counts and averages existing cells only', () => {
    const wb = createEmptyWorkbook();
    const s = wb.sheets[0]!;
    for (let r = 0; r < 5000; r++) s.setValue(r, 0, r);
    s.setValue(0, 1, 'text');
    s.setValue(1, 1, true);
    const st = computeStats(s, [{ r1: 0, c1: 0, r2: MAX_ROW, c2: MAX_COL }]);
    expect(st.count).toBe(5002);
    expect(st.numCount).toBe(5000);
    expect(st.sum).toBe((4999 * 5000) / 2);
    expect(st.min).toBe(0);
    expect(st.max).toBe(4999);
    expect(st.average).toBeCloseTo(2499.5);
  });

  it('async variant completes for big.xlsx whole-sheet selection', async () => {
    const wb = readXlsx(fixture('big.xlsx'));
    const s = wb.sheets[0]!;
    const t0 = performance.now();
    const st = await new Promise<ReturnType<typeof computeStats>>((res) => computeStatsAsync(s, [{ r1: 0, c1: 0, r2: MAX_ROW, c2: MAX_COL }], null, res));
    expect(performance.now() - t0).toBeLessThan(2000);
    expect(st.count).toBeGreaterThan(900000);
  });
});

describe('General format fit', () => {
  it('drops decimals, then goes scientific, like Excel', () => {
    const fits = (n: number) => (t: string) => t.length <= n;
    expect(fitGeneral(299.666666667, fits(8))).toBe('299.6667');
    expect(fitGeneral(299.666666667, fits(3))).toBe('300');
    expect(fitGeneral(1234567890123, fits(8))).toBe('1.23E+12');
    expect(fitGeneral(0.000012345, fits(8))).toBe('1.23E-05');
    expect(fitGeneral(-1.5, fits(2))).toBe('-2');
    expect(fitGeneral(123456, fits(3))).toBeNull();
  });
});

describe('text helpers', () => {
  it('resolves name-box entries', () => {
    const wb = readXlsx(fixture('shipments.xlsx'));
    expect(resolveAddress(wb, 0, 'B7')).toEqual({ sheet: 0, range: { r1: 6, c1: 1, r2: 6, c2: 1 } });
    expect(resolveAddress(wb, 0, 'a1:c3')?.range).toEqual({ r1: 0, c1: 0, r2: 2, c2: 2 });
    expect(resolveAddress(wb, 0, 'Rates!B2')?.sheet).toBe(1);
    expect(resolveAddress(wb, 0, 'Nope!B2')).toBeNull();
    expect(resolveAddress(wb, 0, 'hello world')).toBeNull();
  });

  it('formula-bar text shows formulas and editable values', () => {
    const wb = readXlsx(fixture('shipments.xlsx'));
    const s = wb.sheets[0]!;
    expect(editText(s, 1, 6)).toBe('=E2*F2');
    expect(editText(s, 0, 0)).toBe('Ref');
    expect(editText(s, 1, 3)).toMatch(/^\d+\/\d+\/\d{4}$/); // date cell
  });

  it('print HTML escapes content and keeps merges', () => {
    const wb = readXlsx(fixture('shipments.xlsx'));
    const s = wb.sheets[0]!;
    s.setValue(3, 0, '<b>x</b>');
    const html = sheetToPrintHtml(wb, s, null, 'T');
    expect(html).toContain('&lt;b&gt;x&lt;/b&gt;');
    expect(html).toMatch(/colspan="2"/);
  });
});

describe('SheetView geometry and hit testing', () => {
  beforeAll(stubCanvas);

  function makeView() {
    const wb = readXlsx(fixture('shipments.xlsx'));
    const v = new SheetView(wb);
    document.body.append(v.el);
    Object.defineProperty(v.el, 'clientWidth', { value: 1000, configurable: true });
    Object.defineProperty(v.el, 'clientHeight', { value: 600, configurable: true });
    v.setSheet(wb.sheets[0]!);
    v.renderNow();
    return v;
  }

  it('maps pointer positions to cells, headers, corner and resize handles', () => {
    const v = makeView();
    const g = v.geometry!;
    expect(g.fr).toBe(v.sheet.view.frozenRows);
    const b2 = v.cellRect(1, 1);
    let h = v.hitTest(b2.x + 3, b2.y + 3);
    expect([h.area, h.row, h.col]).toEqual(['cell', 1, 1]);
    h = v.hitTest(2, 2);
    expect(h.area).toBe('corner');
    h = v.hitTest(b2.x + 5, 5);
    expect([h.area, h.col, h.resizeCol]).toEqual(['colHeader', 1, -1]);
    h = v.hitTest(b2.x + b2.w - 1, 5);
    expect(h.resizeCol).toBe(1);
    h = v.hitTest(5, b2.y + 5);
    expect([h.area, h.row]).toEqual(['rowHeader', 1]);
    h = v.hitTest(5, b2.y + b2.h);
    expect(h.resizeRow).toBe(1);
    v.destroy();
  });

  it('scrolls cells into view and keeps hit testing consistent after scrolling', () => {
    const v = makeView();
    v.scrollToCell(150, 30);
    v.renderNow();
    const r = v.cellRect(150, 30);
    expect(r.x).toBeGreaterThan(0);
    expect(r.y + r.h).toBeLessThanOrEqual(600);
    const h = v.hitTest(r.x + 2, r.y + 2);
    expect([h.row, h.col]).toEqual([150, 30]);
    // Frozen row 1 stays put while scrolled.
    if (v.sheet.view.frozenRows) expect(v.cellRect(0, 30).y).toBeLessThan(25);
    v.destroy();
  });

  it('merged cells report the whole merge rect', () => {
    const v = makeView();
    const m = v.sheet.merges.all[0]!;
    const r = v.cellRect(m.r2, m.c2);
    const tl = v.cellRect(m.r1, m.c1);
    expect(r).toEqual(tl);
    expect(r.w).toBeGreaterThan(v.cols.size(m.c1) - 1);
    v.destroy();
  });

  it('extent grows to the target cell (Excel-like scrollbars)', () => {
    const v = makeView();
    v.scrollToCell(500000, 0);
    v.renderNow();
    expect(v.firstVisibleCell().row).toBeGreaterThan(499000);
    v.destroy();
  });
});

describe('ctrl+wheel zoom', () => {
  it('one mouse-wheel notch is a ~10% step; trackpad deltas stay smooth', async () => {
    const { wheelZoomFactor } = await import('./interact');
    expect(wheelZoomFactor(-100)).toBeCloseTo(1.105, 2);
    expect(wheelZoomFactor(-300)).toBeCloseTo(1.105, 2);
    expect(wheelZoomFactor(100)).toBeCloseTo(0.905, 2);
    expect(wheelZoomFactor(-3, 1)).toBeCloseTo(1.105, 2);
    expect(wheelZoomFactor(-2)).toBeCloseTo(1.02, 2);
  });
});
