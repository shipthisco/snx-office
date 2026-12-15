/**
 * Pure page-layout math for the PDF viewer: page boxes at a zoom, visible range by binary search,
 * fit-width / fit-page zoom, zoom steps and canvas pixel clamping. No DOM, no pdf.js.
 *
 * Units: page sizes are PDF points (already multiplied by /UserUnit). Layout output is CSS pixels.
 * `zoom` 1 means 100 %, i.e. one PDF point = 96/72 CSS px (real size on a 96 dpi screen).
 */

export const PDF_TO_CSS = 96 / 72;

export interface PageSize {
  /** Unrotated width/height in PDF points. */
  w: number;
  h: number;
  /** Intrinsic /Rotate of the page (0, 90, 180, 270). */
  rotate: number;
}

/** 'none' = one page per row; 'odd' = pairs 1-2, 3-4…; 'even' = page 1 alone, then 2-3, 4-5… (book with cover). */
export type SpreadMode = 'none' | 'odd' | 'even';

export interface LayoutOptions {
  zoom: number;
  /** Extra clockwise view rotation applied on top of each page's /Rotate. */
  rotation: number;
  spread: SpreadMode;
  /** Vertical gap between rows and horizontal gap between pages in a spread (CSS px). */
  gap: number;
  /** Padding around the whole document (CSS px). */
  padding: number;
  /** Width of the scroll viewport; content is centred inside it when narrower. */
  viewportWidth: number;
}

export interface Layout {
  count: number;
  /** Per page box in CSS px, relative to the scroll content origin. */
  x: Float64Array;
  y: Float64Array;
  w: Float64Array;
  h: Float64Array;
  /** Effective rotation per page (intrinsic + view), normalised to 0/90/180/270. */
  rot: Uint16Array;
  /** Per row: top, bottom and index of the first page. Rows are sorted by top. */
  rowTop: Float64Array;
  rowBottom: Float64Array;
  rowFirst: Int32Array;
  /** Row index of every page. */
  pageRow: Int32Array;
  width: number;
  height: number;
}

export function normRotation(r: number): number {
  return (((Math.round(r / 90) * 90) % 360) + 360) % 360;
}

/** Display size of a page (CSS px) for a zoom and an extra view rotation. */
export function displaySize(s: PageSize, zoom: number, rotation: number): { w: number; h: number } {
  const r = normRotation(s.rotate + rotation);
  const k = zoom * PDF_TO_CSS;
  return r % 180 === 0 ? { w: s.w * k, h: s.h * k } : { w: s.h * k, h: s.w * k };
}

/** Group page indices into rows according to the spread mode. */
export function spreadRows(count: number, spread: SpreadMode): number[][] {
  const rows: number[][] = [];
  if (spread === 'none') {
    for (let i = 0; i < count; i++) rows.push([i]);
    return rows;
  }
  let i = 0;
  if (spread === 'even' && count > 0) rows.push([i++]);
  for (; i < count; i += 2) rows.push(i + 1 < count ? [i, i + 1] : [i]);
  return rows;
}

/** O(n) once per zoom/rotation/spread/size change; never per frame. */
export function computeLayout(sizes: readonly PageSize[], o: LayoutOptions): Layout {
  const n = sizes.length;
  const rows = spreadRows(n, o.spread);
  const L: Layout = {
    count: n,
    x: new Float64Array(n),
    y: new Float64Array(n),
    w: new Float64Array(n),
    h: new Float64Array(n),
    rot: new Uint16Array(n),
    rowTop: new Float64Array(rows.length),
    rowBottom: new Float64Array(rows.length),
    rowFirst: new Int32Array(rows.length),
    pageRow: new Int32Array(n),
    width: 0,
    height: 0,
  };
  for (let i = 0; i < n; i++) {
    const d = displaySize(sizes[i], o.zoom, o.rotation);
    L.w[i] = Math.floor(d.w);
    L.h[i] = Math.floor(d.h);
    L.rot[i] = normRotation(sizes[i].rotate + o.rotation);
  }
  // Widest row decides the content width; every row is centred in it.
  const rowW = rows.map((r) => r.reduce((s, p) => s + L.w[p], 0) + o.gap * (r.length - 1));
  const maxRow = rowW.reduce((a, b) => Math.max(a, b), 0);
  const contentW = Math.max(maxRow + o.padding * 2, o.viewportWidth);
  let y = o.padding;
  rows.forEach((r, ri) => {
    const rh = r.reduce((m, p) => Math.max(m, L.h[p]), 0);
    let x = Math.floor((contentW - rowW[ri]) / 2);
    for (const p of r) {
      L.x[p] = x;
      L.y[p] = y + Math.floor((rh - L.h[p]) / 2);
      L.pageRow[p] = ri;
      x += L.w[p] + o.gap;
    }
    L.rowTop[ri] = y;
    L.rowBottom[ri] = y + rh;
    L.rowFirst[ri] = r[0] ?? 0;
    y += rh + o.gap;
  });
  L.width = contentW;
  L.height = rows.length ? y - o.gap + o.padding : o.padding * 2;
  return L;
}

/** First row whose bottom is below `top` (binary search). */
function firstRowBelow(L: Layout, top: number): number {
  let lo = 0;
  let hi = L.rowTop.length - 1;
  let ans = L.rowTop.length;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (L.rowBottom[mid] > top) {
      ans = mid;
      hi = mid - 1;
    } else lo = mid + 1;
  }
  return ans;
}

/** Inclusive range of page indices intersecting [top, bottom). Returns [0, -1] when none. O(log n). */
export function visibleRange(L: Layout, top: number, bottom: number): [number, number] {
  const rows = L.rowTop.length;
  if (!rows) return [0, -1];
  const r0 = firstRowBelow(L, top);
  if (r0 >= rows || L.rowTop[r0] >= bottom) return [0, -1];
  let r1 = r0;
  // Rows are few per screen; walk forward.
  while (r1 + 1 < rows && L.rowTop[r1 + 1] < bottom) r1++;
  const first = L.rowFirst[r0];
  const last = r1 + 1 < rows ? L.rowFirst[r1 + 1] - 1 : L.count - 1;
  return [first, last];
}

/** The "current" page: the one with the largest visible area in the window (ties → the earlier). */
export function currentPage(L: Layout, top: number, bottom: number, left = 0, right = Infinity): number {
  const [a, b] = visibleRange(L, top, bottom);
  if (b < a) return 0;
  let best = a;
  let bestArea = -1;
  for (let i = a; i <= b; i++) {
    const vh = Math.min(bottom, L.y[i] + L.h[i]) - Math.max(top, L.y[i]);
    const vw = Math.min(right, L.x[i] + L.w[i]) - Math.max(left, L.x[i]);
    const area = Math.max(0, vh) * Math.max(0, vw === -Infinity ? L.w[i] : vw);
    if (area > bestArea + 0.5) {
      best = i;
      bestArea = area;
    }
  }
  return best;
}

export interface FitParams {
  sizes: readonly PageSize[];
  /** Page whose row is used to fit (usually the current page). */
  page: number;
  rotation: number;
  spread: SpreadMode;
  gap: number;
  padding: number;
  viewportWidth: number;
  viewportHeight: number;
}

function rowOf(p: FitParams): number[] {
  return spreadRows(p.sizes.length, p.spread).find((r) => r.includes(p.page)) ?? [p.page];
}

/** Zoom at which the current row fills the viewport width. */
export function fitWidthZoom(p: FitParams): number {
  const row = rowOf(p);
  const w1 = row.reduce((s, i) => s + (p.sizes[i] ? displaySize(p.sizes[i], 1, p.rotation).w : 0), 0);
  const avail = p.viewportWidth - p.padding * 2 - p.gap * (row.length - 1);
  return w1 > 0 ? clampZoom(avail / w1) : 1;
}

/** Zoom at which the current row fits entirely (width and height). */
export function fitPageZoom(p: FitParams): number {
  const row = rowOf(p);
  const h1 = row.reduce((m, i) => Math.max(m, p.sizes[i] ? displaySize(p.sizes[i], 1, p.rotation).h : 0), 0);
  const byH = h1 > 0 ? (p.viewportHeight - p.padding * 2) / h1 : 1;
  return clampZoom(Math.min(fitWidthZoom(p), byH));
}

export const MIN_ZOOM = 0.1;
export const MAX_ZOOM = 8;
export const ZOOM_STEPS = [0.1, 0.25, 0.33, 0.5, 0.67, 0.75, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4, 5, 6.4, 8];

export function clampZoom(z: number): number {
  if (!Number.isFinite(z)) return 1;
  return Math.min(MAX_ZOOM, Math.max(MIN_ZOOM, z));
}

/** Next preset step above/below the current zoom. */
export function stepZoom(z: number, dir: 1 | -1): number {
  const eps = 1e-3;
  if (dir > 0) return ZOOM_STEPS.find((s) => s > z + eps) ?? MAX_ZOOM;
  for (let i = ZOOM_STEPS.length - 1; i >= 0; i--) if (ZOOM_STEPS[i] < z - eps) return ZOOM_STEPS[i];
  return MIN_ZOOM;
}

/**
 * Device-pixel scale for a page canvas: devicePixelRatio, lowered when the canvas would exceed
 * `maxPixels` (browsers fail silently on oversized canvases, iOS around 16 MP).
 */
export function outputScale(cssW: number, cssH: number, dpr: number, maxPixels: number): number {
  const area = cssW * cssH * dpr * dpr;
  if (area <= maxPixels || area === 0) return dpr;
  return Math.sqrt(maxPixels / (cssW * cssH));
}

/**
 * Scroll offset that keeps the document point under (px, py) — viewport coordinates — fixed when the
 * zoom changes from z0 to z1. Approximation that ignores fixed padding/gaps scaling, then corrected by
 * the caller via page-relative anchoring where available.
 */
export function anchoredScroll(scroll: number, pointer: number, z0: number, z1: number): number {
  return (scroll + pointer) * (z1 / z0) - pointer;
}

/** Where a page-relative point (fraction of the page box) lands in content coordinates. */
export function pagePoint(L: Layout, page: number, fx: number, fy: number): { x: number; y: number } {
  return { x: L.x[page] + fx * L.w[page], y: L.y[page] + fy * L.h[page] };
}

/** Pages to keep rendered: the visible range plus `ahead` pages in the scroll direction and `behind` the other way. */
export function keepRange(first: number, last: number, count: number, dir: 1 | -1, ahead: number, behind: number): [number, number] {
  if (last < first) return [0, -1];
  const a = dir > 0 ? behind : ahead;
  const b = dir > 0 ? ahead : behind;
  return [Math.max(0, first - a), Math.min(count - 1, last + b)];
}
