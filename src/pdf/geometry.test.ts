import { describe, expect, it } from 'vitest';
import {
  PDF_TO_CSS,
  clampZoom,
  computeLayout,
  currentPage,
  displaySize,
  fitPageZoom,
  fitWidthZoom,
  keepRange,
  normRotation,
  outputScale,
  spreadRows,
  stepZoom,
  visibleRange,
  type LayoutOptions,
  type PageSize,
} from './geometry';

const A4: PageSize = { w: 595, h: 842, rotate: 0 };
const LAND: PageSize = { w: 842, h: 595, rotate: 0 };
const opts = (o: Partial<LayoutOptions> = {}): LayoutOptions => ({ zoom: 1, rotation: 0, spread: 'none', gap: 10, padding: 12, viewportWidth: 1000, ...o });

describe('geometry', () => {
  it('normalises rotation', () => {
    expect(normRotation(-90)).toBe(270);
    expect(normRotation(450)).toBe(90);
    expect(normRotation(360)).toBe(0);
  });

  it('display size honours zoom and rotation', () => {
    expect(displaySize(A4, 1, 0).w).toBeCloseTo(595 * PDF_TO_CSS);
    const r = displaySize(A4, 2, 90);
    expect(r.w).toBeCloseTo(842 * PDF_TO_CSS * 2);
    expect(r.h).toBeCloseTo(595 * PDF_TO_CSS * 2);
    // intrinsic /Rotate 90 plus view 90 = 180 → portrait again
    expect(displaySize({ ...A4, rotate: 90 }, 1, 90).w).toBeCloseTo(595 * PDF_TO_CSS);
  });

  it('stacks pages with gaps and padding', () => {
    const L = computeLayout([A4, A4, A4], opts());
    const h = Math.floor(842 * PDF_TO_CSS);
    expect(L.y[0]).toBe(12);
    expect(L.y[1]).toBe(12 + h + 10);
    expect(L.height).toBe(12 + 3 * h + 2 * 10 + 12);
    // centred in the 1000px viewport
    expect(L.x[0]).toBe(Math.floor((1000 - L.w[0]) / 2));
  });

  it('centres mixed-size pages within the widest one', () => {
    const L = computeLayout([A4, LAND], opts({ viewportWidth: 0 }));
    expect(L.width).toBe(L.w[1] + 24);
    expect(L.x[1]).toBe(12);
    expect(L.x[0]).toBeGreaterThan(12);
  });

  it('groups spreads', () => {
    expect(spreadRows(5, 'none')).toEqual([[0], [1], [2], [3], [4]]);
    expect(spreadRows(5, 'odd')).toEqual([[0, 1], [2, 3], [4]]);
    expect(spreadRows(5, 'even')).toEqual([[0], [1, 2], [3, 4]]);
    const L = computeLayout([A4, A4, A4], opts({ spread: 'odd' }));
    expect(L.y[0]).toBe(L.y[1]);
    expect(L.x[1]).toBe(L.x[0] + L.w[0] + 10);
    expect(L.pageRow[2]).toBe(1);
  });

  it('finds the visible range by binary search on 300 pages', () => {
    const sizes = Array.from({ length: 300 }, () => A4);
    const L = computeLayout(sizes, opts());
    const ph = L.h[0] + 10;
    expect(visibleRange(L, 0, 800)).toEqual([0, 0]);
    expect(visibleRange(L, 0, 12 + ph + 5)).toEqual([0, 1]);
    const top = L.y[150] + 10;
    const [a, b] = visibleRange(L, top, top + 1200);
    expect(a).toBe(150);
    expect(b).toBe(151);
    expect(visibleRange(L, L.height + 10, L.height + 100)).toEqual([0, -1]);
    // gap between pages: nothing straddling
    expect(visibleRange(L, L.y[1] - 9, L.y[1] - 1)).toEqual([0, -1]);
  });

  it('visible range includes both pages of a spread', () => {
    const L = computeLayout(Array.from({ length: 10 }, () => A4), opts({ spread: 'odd' }));
    expect(visibleRange(L, L.y[4] + 1, L.y[4] + 100)).toEqual([4, 5]);
  });

  it('current page is the one with most visible area', () => {
    const L = computeLayout(Array.from({ length: 10 }, () => A4), opts());
    const top = L.y[3] + L.h[3] * 0.7;
    expect(currentPage(L, top, top + 800)).toBe(4);
    const top2 = L.y[3] + L.h[3] * 0.2;
    expect(currentPage(L, top2, top2 + 800)).toBe(3);
  });

  it('fits width and page', () => {
    const p = { sizes: [A4], page: 0, rotation: 0, spread: 'none' as const, gap: 10, padding: 12, viewportWidth: 1024, viewportHeight: 768 };
    expect(fitWidthZoom(p) * 595 * PDF_TO_CSS).toBeCloseTo(1000);
    expect(fitPageZoom(p) * 842 * PDF_TO_CSS).toBeCloseTo(768 - 24);
    // rotated: width is the long side
    expect(fitWidthZoom({ ...p, rotation: 90 }) * 842 * PDF_TO_CSS).toBeCloseTo(1000);
    // two-page spread halves the zoom (roughly)
    const two = fitWidthZoom({ ...p, sizes: [A4, A4], spread: 'odd' });
    expect(two * (2 * 595 * PDF_TO_CSS) + 10).toBeCloseTo(1000);
  });

  it('steps and clamps zoom', () => {
    expect(stepZoom(1, 1)).toBe(1.1);
    expect(stepZoom(1, -1)).toBe(0.9);
    expect(stepZoom(1.05, 1)).toBe(1.1);
    expect(stepZoom(1.05, -1)).toBe(1);
    expect(stepZoom(8, 1)).toBe(8);
    expect(stepZoom(0.1, -1)).toBe(0.1);
    expect(clampZoom(100)).toBe(8);
    expect(clampZoom(NaN)).toBe(1);
  });

  it('caps canvas pixels by lowering the output scale', () => {
    expect(outputScale(800, 1000, 2, 16e6)).toBe(2);
    const s = outputScale(4000, 5000, 2, 16e6);
    expect(s).toBeLessThan(2);
    expect(4000 * 5000 * s * s).toBeCloseTo(16e6);
  });

  it('keeps a bounded window biased in the scroll direction', () => {
    expect(keepRange(10, 11, 300, 1, 2, 1)).toEqual([9, 13]);
    expect(keepRange(10, 11, 300, -1, 2, 1)).toEqual([8, 12]);
    expect(keepRange(0, 0, 1, 1, 2, 1)).toEqual([0, 0]);
    expect(keepRange(5, 4, 300, 1, 2, 1)).toEqual([0, -1]);
  });
});
