/**
 * Selection model (pure, no DOM): a list of ranges, the active cell and the anchor of the range being
 * extended. Navigation helpers implement Excel's keyboard rules (Ctrl+arrow data-edge jumps, Tab/Enter
 * cycling inside a multi-cell selection, merges treated as one cell).
 */
import type { Range } from '../model';
import { MAX_COL, MAX_ROW, formatRange, cellRef } from '../model';

export interface CellPos {
  row: number;
  col: number;
}

export interface Selection {
  /** Selected ranges; the last one is the one being extended. Never empty. */
  ranges: Range[];
  /** Active cell (always inside the last range). */
  active: CellPos;
  /** Corner of the last range opposite to the extending corner. */
  anchor: CellPos;
}

/** What navigation needs to know about the sheet. */
export interface NavSheet {
  /** True when the cell holds a value (not just a style). */
  hasValue(row: number, col: number): boolean;
  rowHidden(row: number): boolean;
  colHidden(col: number): boolean;
  /** Merge containing the cell, if any. */
  mergeAt(row: number, col: number): Range | undefined;
  /** Grow a range to fully include every merge it touches. */
  expandMerges(r: Range): Range;
  /** Last row / column that may hold a value (-1 when empty). */
  maxRow: number;
  maxCol: number;
}

export function cellSelection(row: number, col: number, merge?: Range): Selection {
  const r = merge ? { ...merge } : { r1: row, c1: col, r2: row, c2: col };
  return { ranges: [r], active: { row, col }, anchor: { row, col } };
}

export function normRange(a: CellPos, b: CellPos): Range {
  return { r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col), r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col) };
}

export function isSingleCell(r: Range): boolean {
  return r.r1 === r.r2 && r.c1 === r.c2;
}

export function isWholeRows(r: Range): boolean {
  return r.c1 === 0 && r.c2 === MAX_COL;
}

export function isWholeCols(r: Range): boolean {
  return r.r1 === 0 && r.r2 === MAX_ROW;
}

export function lastRange(s: Selection): Range {
  return s.ranges[s.ranges.length - 1]!;
}

/** Address shown in the name box: the active cell (as Excel does outside of a drag). */
export function selectionLabel(s: Selection): string {
  return cellRef(s.active.row, s.active.col);
}

/** "A1:C3" style label of the last range (shown while dragging). */
export function rangeLabel(s: Selection): string {
  return formatRange(lastRange(s));
}

/** Replace the last range with anchor..to (Shift+click / Shift+arrow / drag). */
export function extendTo(s: Selection, to: CellPos, nav?: NavSheet): Selection {
  let r = normRange(s.anchor, to);
  if (nav) r = nav.expandMerges(r);
  const ranges = s.ranges.slice(0, -1);
  ranges.push(r);
  return { ranges, active: s.active, anchor: s.anchor };
}

/** Add a new range (Ctrl/Cmd+click). */
export function addRange(s: Selection, r: Range, active: CellPos): Selection {
  return { ranges: [...s.ranges, r], active, anchor: { ...active } };
}

function clampRow(r: number): number {
  return Math.max(0, Math.min(MAX_ROW, r));
}
function clampCol(c: number): number {
  return Math.max(0, Math.min(MAX_COL, c));
}

/** One visible step from (row, col) in direction (dr, dc), skipping hidden rows/cols and merges. */
export function stepCell(nav: NavSheet, pos: CellPos, dr: number, dc: number): CellPos {
  let { row, col } = pos;
  const m = nav.mergeAt(row, col);
  if (m) {
    // Leave the merge from its far edge.
    if (dr > 0) row = m.r2;
    if (dr < 0) row = m.r1;
    if (dc > 0) col = m.c2;
    if (dc < 0) col = m.c1;
  }
  let r = row;
  let c = col;
  if (dr) {
    do r += dr;
    while (r >= 0 && r <= MAX_ROW && nav.rowHidden(r));
    if (r < 0 || r > MAX_ROW) r = row;
  }
  if (dc) {
    do c += dc;
    while (c >= 0 && c <= MAX_COL && nav.colHidden(c));
    if (c < 0 || c > MAX_COL) c = col;
  }
  const m2 = nav.mergeAt(r, c);
  if (m2) return { row: m2.r1, col: m2.c1 };
  return { row: r, col: c };
}

/**
 * Ctrl+arrow: from a non-empty cell whose neighbour is non-empty, go to the last non-empty cell of the
 * block; otherwise go to the next non-empty cell, or the sheet edge when there is none.
 */
export function jumpEdge(nav: NavSheet, pos: CellPos, dr: number, dc: number): CellPos {
  const limit = dr ? MAX_ROW : MAX_COL;
  const max = dr ? nav.maxRow : nav.maxCol;
  let i = dr ? pos.row : pos.col;
  const d = dr || dc;
  const has = (k: number): boolean => (dr ? nav.hasValue(k, pos.col) : nav.hasValue(pos.row, k));
  const hidden = (k: number): boolean => (dr ? nav.rowHidden(k) : nav.colHidden(k));
  const next = (k: number): number => {
    let j = k + d;
    while (j >= 0 && j <= limit && hidden(j)) j += d;
    return j;
  };
  const done = (k: number): CellPos => (dr ? { row: k, col: pos.col } : { row: pos.row, col: k });
  let n = next(i);
  if (n < 0 || n > limit) return done(i);
  if (has(i) && has(n)) {
    // Walk to the end of the data block.
    while (true) {
      const nn = next(n);
      if (nn < 0 || nn > limit || !has(nn)) return done(n);
      n = nn;
    }
  }
  // Find the next non-empty cell; beyond the used extent there is none.
  i = n;
  while (i >= 0 && i <= limit) {
    if (d > 0 && i > max) return done(lastVisible(limit, hidden));
    if (has(i)) return done(i);
    i = next(i);
  }
  return done(d > 0 ? lastVisible(limit, hidden) : firstVisibleIdx(limit, hidden));
}

function lastVisible(limit: number, hidden: (k: number) => boolean): number {
  let k = limit;
  while (k > 0 && hidden(k)) k--;
  return k;
}
function firstVisibleIdx(limit: number, hidden: (k: number) => boolean): number {
  let k = 0;
  while (k < limit && hidden(k)) k++;
  return k;
}

/** Move the active cell (collapsing the selection). */
export function moveTo(nav: NavSheet, pos: CellPos): Selection {
  const p = { row: clampRow(pos.row), col: clampCol(pos.col) };
  const m = nav.mergeAt(p.row, p.col);
  if (m) return cellSelection(m.r1, m.c1, m);
  return cellSelection(p.row, p.col);
}

/**
 * Shift+arrow (and Shift+Ctrl+arrow): move the extending corner. The corner is the one opposite the
 * anchor in the last range.
 */
export function extendCorner(s: Selection): CellPos {
  const r = lastRange(s);
  return { row: s.anchor.row === r.r1 ? r.r2 : r.r1, col: s.anchor.col === r.c1 ? r.c2 : r.c1 };
}

/**
 * Tab / Enter inside a selection: move the active cell through the selected cells (row-major for Tab,
 * column-major for Enter), wrapping across ranges. Returns null when the selection is a single cell
 * (the caller then does a normal move).
 */
export function cycleActive(s: Selection, nav: NavSheet, byRow: boolean, back: boolean): Selection | null {
  const single = s.ranges.length === 1 && isSingleCell(s.ranges[0]!);
  if (single) return null;
  const merged = nav.mergeAt(s.active.row, s.active.col);
  const only = s.ranges.length === 1 ? s.ranges[0]! : null;
  if (only && merged && merged.r1 === only.r1 && merged.c1 === only.c1 && merged.r2 === only.r2 && merged.c2 === only.c2) return null;
  let ri = s.ranges.findIndex((r) => s.active.row >= r.r1 && s.active.row <= r.r2 && s.active.col >= r.c1 && s.active.col <= r.c2);
  if (ri < 0) ri = s.ranges.length - 1;
  let { row, col } = s.active;
  for (let guard = 0; guard < 100000; guard++) {
    const r = s.ranges[ri]!;
    if (byRow) {
      col += back ? -1 : 1;
      if (col > r.c2) { col = r.c1; row++; }
      if (col < r.c1) { col = r.c2; row--; }
    } else {
      row += back ? -1 : 1;
      if (row > r.r2) { row = r.r1; col++; }
      if (row < r.r1) { row = r.r2; col--; }
    }
    if (row > r.r2 || row < r.r1 || col > r.c2 || col < r.c1) {
      ri = (ri + (back ? s.ranges.length - 1 : 1)) % s.ranges.length;
      const nr = s.ranges[ri]!;
      row = back ? nr.r2 : nr.r1;
      col = back ? nr.c2 : nr.c1;
    }
    if (nav.rowHidden(row) || nav.colHidden(col)) continue;
    const m = nav.mergeAt(row, col);
    if (m && (m.r1 !== row || m.c1 !== col)) continue;
    return { ranges: s.ranges, active: { row, col }, anchor: s.anchor };
  }
  return null;
}

/** Bounding range of every selected range. */
export function selectionBounds(s: Selection): Range {
  const out = { ...s.ranges[0]! };
  for (const r of s.ranges) {
    out.r1 = Math.min(out.r1, r.r1);
    out.c1 = Math.min(out.c1, r.c1);
    out.r2 = Math.max(out.r2, r.r2);
    out.c2 = Math.max(out.c2, r.c2);
  }
  return out;
}

/** True when (row, col) is inside any selected range. */
export function isSelected(s: Selection, row: number, col: number): boolean {
  for (const r of s.ranges) if (row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2) return true;
  return false;
}
