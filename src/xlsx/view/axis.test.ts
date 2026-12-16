import { describe, expect, it } from 'vitest';
import { AxisLayout, colWidthToPx, defaultColPx, pxToColWidth, ptToPx } from './axis';

describe('AxisLayout', () => {
  it('computes offsets with sparse overrides and hidden entries', () => {
    const a = new AxisLayout(20, 1048576);
    a.setOverrides([2, 5, 6], [40, 0, 10]);
    expect(a.offset(0)).toBe(0);
    expect(a.offset(2)).toBe(40);
    expect(a.offset(3)).toBe(80);
    expect(a.offset(5)).toBe(120);
    expect(a.offset(6)).toBe(120); // row 5 hidden
    expect(a.offset(7)).toBe(130);
    expect(a.offset(8)).toBe(150);
    expect(a.total).toBe(1048576 * 20 + 20 - 20 - 10);
  });

  it('indexAt is the inverse of offset and skips hidden indices', () => {
    const a = new AxisLayout(20, 1048576);
    a.setOverrides([2, 5, 6], [40, 0, 10]);
    expect(a.indexAt(0)).toBe(0);
    expect(a.indexAt(39.9)).toBe(1);
    expect(a.indexAt(40)).toBe(2);
    expect(a.indexAt(79)).toBe(2);
    expect(a.indexAt(120)).toBe(6); // 5 is hidden: position 120 is row 6
    expect(a.indexAt(129)).toBe(6);
    expect(a.indexAt(130)).toBe(7);
    expect(a.indexAt(1e12)).toBe(1048575);
    for (const i of [0, 1, 7, 1000, 999999, 1048575]) expect(a.indexAt(a.offset(i))).toBe(i);
  });

  it('is fast on 1M rows with many overrides', () => {
    const a = new AxisLayout(20, 1048576);
    const idx: number[] = [];
    const sz: number[] = [];
    for (let i = 0; i < 100000; i++) {
      idx.push(i * 10);
      sz.push(30);
    }
    a.setOverrides(idx, sz);
    const t0 = performance.now();
    let s = 0;
    for (let k = 0; k < 100000; k++) s += a.indexAt(k * 200);
    expect(performance.now() - t0).toBeLessThan(500);
    expect(s).toBeGreaterThan(0);
    expect(a.offset(10)).toBe(30 + 9 * 20);
  });

  it('step / moveBy skip hidden indices', () => {
    const a = new AxisLayout(20, 100);
    a.setOverrides([3, 4], [0, 0]);
    expect(a.step(2, 1)).toBe(5);
    expect(a.step(5, -1)).toBe(2);
    expect(a.step(0, -1)).toBe(0);
    expect(a.moveBy(0, 100)).toBe(7); // 5 visible rows of 20 = 100px, hidden 3,4 cost nothing
  });
});

describe('unit conversion', () => {
  it('converts Excel widths and heights like Excel does', () => {
    expect(colWidthToPx(9.140625)).toBe(64);
    expect(defaultColPx(8.71, false)).toBe(64);
    expect(colWidthToPx(pxToColWidth(100))).toBe(100);
    expect(colWidthToPx(pxToColWidth(37))).toBe(37);
    expect(ptToPx(15)).toBe(20);
  });
});
