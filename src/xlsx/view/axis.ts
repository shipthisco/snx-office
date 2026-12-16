/**
 * Pixel geometry of one sheet axis (rows or columns) at zoom 1, in CSS px.
 *
 * Every index has the default size except a sparse, sorted list of overrides (custom heights/widths,
 * hidden = 0). offset(i) = i * def + (sum of (size - def) over overrides before i), so we keep the
 * override indices plus a prefix sum of their deltas: offset() and indexAt() are binary searches,
 * O(log k · log n) with k overrides, independent of the sheet length (1,048,576 rows is fine).
 */
import type { AxisProps, ColProps, RowProps } from '../model';

/** Max digit width of the default font (Calibri 11) in px; Excel's column width unit. */
export const MDW = 7;

/** OOXML column width (characters incl. padding) -> px, as Excel computes it. */
export function colWidthToPx(width: number): number {
  return Math.max(0, Math.trunc(((256 * width + Math.trunc(128 / MDW)) / 256) * MDW));
}

/** px -> OOXML column width. Round-trips through colWidthToPx. */
export function pxToColWidth(px: number): number {
  return Math.round((px / MDW) * 256) / 256;
}

/** Default column width in px: Excel rounds the default up to a multiple of 8 px. */
export function defaultColPx(defaultColWidth: number, explicit: boolean): number {
  if (explicit) return colWidthToPx(defaultColWidth);
  return Math.ceil((defaultColWidth * MDW) / 8) * 8;
}

/** Points -> px (96 dpi). */
export function ptToPx(pt: number): number {
  return Math.round((pt * 96) / 72);
}

export function pxToPt(px: number): number {
  return Math.round(px * 0.75 * 4) / 4;
}

export class AxisLayout {
  /** Override indices, ascending. */
  private idx: Int32Array = new Int32Array(0);
  /** Override sizes, parallel to idx. */
  private sz: Float64Array = new Float64Array(0);
  /** pre[k] = sum of (sz[j] - def) for j < k. Length idx.length + 1. */
  private pre: Float64Array = new Float64Array(1);

  constructor(
    public def: number,
    /** Number of indices on the axis (1,048,576 rows / 16,384 cols). */
    public readonly count: number
  ) {}

  /** Replace the override list. `entries` must be sorted by index and contain no duplicates. */
  setOverrides(entries: ArrayLike<number>, sizes: ArrayLike<number>): void {
    const n = entries.length;
    this.idx = Int32Array.from(entries);
    this.sz = Float64Array.from(sizes);
    this.pre = new Float64Array(n + 1);
    for (let k = 0; k < n; k++) this.pre[k + 1] = this.pre[k]! + (this.sz[k]! - this.def);
  }

  /** Number of overrides with index < i. */
  private rank(i: number): number {
    const a = this.idx;
    let lo = 0;
    let hi = a.length;
    while (lo < hi) {
      const m = (lo + hi) >> 1;
      if (a[m]! < i) lo = m + 1;
      else hi = m;
    }
    return lo;
  }

  size(i: number): number {
    const k = this.rank(i);
    return k < this.idx.length && this.idx[k] === i ? this.sz[k]! : this.def;
  }

  /** Start position of index i (i may equal count: total length). */
  offset(i: number): number {
    return i * this.def + this.pre[this.rank(i)]!;
  }

  get total(): number {
    return this.offset(this.count);
  }

  /**
   * Index whose span contains `pos` (the last index with offset <= pos, which skips zero-size hidden
   * indices). Clamped to [0, count - 1].
   */
  indexAt(pos: number): number {
    if (pos <= 0) return this.firstVisible(0);
    let lo = 0;
    let hi = this.count - 1;
    while (lo < hi) {
      const m = (lo + hi + 1) >> 1;
      if (this.offset(m) <= pos) lo = m;
      else hi = m - 1;
    }
    return lo;
  }

  isHidden(i: number): boolean {
    return this.size(i) <= 0;
  }

  /** First index >= i with a non-zero size (or count - 1). */
  firstVisible(i: number): number {
    while (i < this.count - 1 && this.size(i) <= 0) i++;
    return i;
  }

  /** Next visible index after i in direction dir (+1/-1), or i itself when there is none. */
  step(i: number, dir: 1 | -1): number {
    for (let j = i + dir; j >= 0 && j < this.count; j += dir) if (this.size(j) > 0) return j;
    return i;
  }

  /** Visible index reached by moving `px` pixels from the start of i (for PageUp/PageDown). */
  moveBy(i: number, px: number): number {
    const target = this.offset(i) + px;
    const j = this.indexAt(Math.max(0, target));
    return this.size(j) > 0 ? j : this.step(j, px >= 0 ? 1 : -1);
  }
}

/** Build the row layout from row props (heights in pt; hidden rows have size 0). */
export function buildRowLayout(rows: AxisProps<RowProps>, defaultHeightPt: number, count: number): AxisLayout {
  const def = ptToPx(defaultHeightPt);
  const layout = new AxisLayout(def, count);
  const idx: number[] = [];
  const sz: number[] = [];
  rows.forEach((p, i) => {
    if (i >= count) return;
    const size = p.hidden ? 0 : p.ht !== undefined ? ptToPx(p.ht) : def;
    if (size !== def) {
      idx.push(i);
      sz.push(size);
    }
  });
  layout.setOverrides(idx, sz);
  return layout;
}

/** Build the column layout from column props (widths in characters; hidden = 0). */
export function buildColLayout(cols: AxisProps<ColProps>, defPx: number, count: number): AxisLayout {
  const layout = new AxisLayout(defPx, count);
  const idx: number[] = [];
  const sz: number[] = [];
  cols.forEach((p, i) => {
    if (i >= count) return;
    const size = p.hidden ? 0 : p.width !== undefined ? colWidthToPx(p.width) : defPx;
    if (size !== defPx) {
      idx.push(i);
      sz.push(size);
    }
  });
  layout.setOverrides(idx, sz);
  return layout;
}
