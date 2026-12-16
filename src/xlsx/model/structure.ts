/**
 * Structural edits: insert/delete rows and columns. Moves cells, row/col props, merges, hyperlinks,
 * comments, conditional-format / validation ranges, the autofilter and array-formula refs.
 * Formula *text* is rewritten by the formula engine (FormulaEngineApi.shift); apply its result with
 * sheet.setFormula.
 */
import type { Range } from './types';
import type { Sheet } from './sheet';
import { formatRange, parseRange, MAX_COL, MAX_ROW } from './refs';

export type Axis = 'row' | 'col';

/** Shift an inclusive span [a, b] for an insert (count > 0) / delete (count < 0) at `at`. null = deleted. */
export function shiftSpan(a: number, b: number, at: number, count: number, max: number): [number, number] | null {
  if (count > 0) {
    if (b < at) return [a, b];
    if (a >= at) return [Math.min(max, a + count), Math.min(max, b + count)];
    return [a, Math.min(max, b + count)]; // insert inside grows the span
  }
  const del = -count;
  const end = at + del - 1;
  if (b < at) return [a, b];
  if (a > end) return [a - del, b - del];
  if (a >= at && b <= end) return null;
  const na = a < at ? a : at;
  const nb = b > end ? b - del : at - 1;
  return nb < na ? null : [na, nb];
}

export function shiftRange(r: Range, axis: Axis, at: number, count: number): Range | null {
  if (axis === 'row') {
    const s = shiftSpan(r.r1, r.r2, at, count, MAX_ROW);
    return s ? { r1: s[0], c1: r.c1, r2: s[1], c2: r.c2 } : null;
  }
  const s = shiftSpan(r.c1, r.c2, at, count, MAX_COL);
  return s ? { r1: r.r1, c1: s[0], r2: r.r2, c2: s[1] } : null;
}

function shiftRanges(list: Range[], axis: Axis, at: number, count: number): Range[] {
  const out: Range[] = [];
  for (const r of list) {
    const n = shiftRange(r, axis, at, count);
    if (n) out.push(n);
  }
  return out;
}

function shiftIndex(i: number, at: number, count: number): number | null {
  if (i < at) return i;
  if (count < 0 && i < at - count) return null;
  return i + count;
}

/** Insert (count > 0) or delete (count < 0) rows or columns starting at `at`. */
export function shiftSheet(sheet: Sheet, axis: Axis, at: number, count: number): void {
  if (count === 0) return;
  sheet.ensureLoaded();
  sheet.unshareFormulas();
  if (axis === 'row') {
    sheet.cells.shiftRows(at, count);
    sheet.rows.shift(at, count);
  } else {
    sheet.cells.shiftCols(at, count);
    sheet.cols.shift(at, count);
  }

  sheet.merges.setAll(shiftRanges([...sheet.merges.all], axis, at, count).filter((m) => m.r1 !== m.r2 || m.c1 !== m.c2));

  sheet.hyperlinks = sheet.hyperlinks.flatMap((h) => {
    const ref = shiftRange(h.ref, axis, at, count);
    return ref ? [{ ...h, ref }] : [];
  });

  let commentsMoved = false;
  sheet.comments = sheet.comments.flatMap((c) => {
    const old = axis === 'row' ? c.row : c.col;
    const i = shiftIndex(old, at, count);
    if (i !== old) commentsMoved = true;
    if (i === null) return [];
    return [axis === 'row' ? { ...c, row: i } : { ...c, col: i }];
  });
  // the comments part and its VML anchors must be regenerated on save
  if (commentsMoved) sheet.commentsEdited = true;

  sheet.conditionalFormats = sheet.conditionalFormats.flatMap((cf) => {
    const ranges = shiftRanges(cf.ranges, axis, at, count);
    return ranges.length ? [{ ...cf, ranges }] : [];
  });

  sheet.dataValidations = sheet.dataValidations.flatMap((dv) => {
    const ranges = shiftRanges(dv.ranges, axis, at, count);
    return ranges.length ? [{ ...dv, ranges }] : [];
  });

  if (sheet.autoFilter) {
    const r = parseRange(sheet.autoFilter.ref);
    const n = r && shiftRange(r, axis, at, count);
    sheet.autoFilter = n ? { ...sheet.autoFilter, ref: formatRange(n) } : null;
  }

  for (const rec of sheet.formulas) {
    if (!rec?.ref) continue;
    const r = parseRange(rec.ref);
    const n = r && shiftRange(r, axis, at, count);
    if (n) rec.ref = formatRange(n);
  }

  if (sheet.cellAttrs.size) {
    const next = new Map<number, string>();
    for (const [k, v] of sheet.cellAttrs) {
      const row = Math.floor(k / 16384);
      const col = k % 16384;
      const i = shiftIndex(axis === 'row' ? row : col, at, count);
      if (i === null) continue;
      next.set(axis === 'row' ? i * 16384 + col : row * 16384 + i, v);
    }
    sheet.cellAttrs = next;
  }
  sheet.touch();
}

export const insertRows = (s: Sheet, at: number, count = 1): void => shiftSheet(s, 'row', at, count);
export const deleteRows = (s: Sheet, at: number, count = 1): void => shiftSheet(s, 'row', at, -count);
export const insertCols = (s: Sheet, at: number, count = 1): void => shiftSheet(s, 'col', at, count);
export const deleteCols = (s: Sheet, at: number, count = 1): void => shiftSheet(s, 'col', at, -count);
