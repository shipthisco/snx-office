/**
 * Sparse snapshots of cell regions for undo/redo. Only existing cells are recorded (parallel arrays,
 * no object per cell), so snapshotting a whole column of a 100k-row sheet costs what the column holds.
 * Restoring writes the raw store slots back (type tag, payload, style, formula), which keeps rich
 * strings, blanks with styles and shared-formula followers exactly as they were.
 */
import { T_EMPTY, type FormulaRec, type Range, type SharedGroup, type Sheet } from '../model';

export interface CellSnapshot {
  range: Range;
  rows: number[];
  cols: number[];
  types: number[];
  pays: number[];
  styles: number[];
  /** Formula record copy (fid > 0), shared follower {group, text} (fid < 0) or null. */
  formulas: (FormulaRec | { follower: SharedGroup; fid: number; text: string } | null)[];
  attrs: (string | undefined)[];
}

/** Record every existing cell of `range`. */
export function snapshot(sheet: Sheet, range: Range): CellSnapshot {
  const snap: CellSnapshot = { range: { ...range }, rows: [], cols: [], types: [], pays: [], styles: [], formulas: [], attrs: [] };
  const attrs = sheet.cellAttrs;
  sheet.cells.forEachInRange(range.r1, range.c1, range.r2, range.c2, (r, c, b, i) => {
    snap.rows.push(r);
    snap.cols.push(c);
    snap.types.push(b.t[i]!);
    snap.pays.push(b.n[i]!);
    snap.styles.push(b.s ? b.s[i]! : 0);
    const fid = b.f ? b.f[i]! : 0;
    if (fid > 0) {
      const rec = sheet.formulas[fid - 1];
      snap.formulas.push(rec ? { ...rec, attrs: rec.attrs ? { ...rec.attrs } : undefined } : null);
    } else if (fid < 0) {
      const g = sheet.sharedGroups[-fid - 1];
      snap.formulas.push(g ? { follower: g, fid, text: sheet.getFormula(r, c) ?? '' } : null);
    } else snap.formulas.push(null);
    snap.attrs.push(attrs.size ? attrs.get(r * 16384 + c) : undefined);
  });
  return snap;
}

/** Number of cells recorded. */
export function snapshotSize(s: CellSnapshot): number {
  return s.rows.length;
}

/** Clear `snap.range` and write the recorded cells back. Calls `touched(r, c)` for every cell that may have changed. */
export function restore(sheet: Sheet, snap: CellSnapshot, touched?: (r: number, c: number) => void): void {
  const { range } = snap;
  const store = sheet.cells;
  // Clear what exists now.
  const clearR: number[] = [];
  const clearC: number[] = [];
  store.forEachInRange(range.r1, range.c1, range.r2, range.c2, (r, c) => {
    clearR.push(r);
    clearC.push(c);
  });
  for (let k = 0; k < clearR.length; k++) {
    store.clear(clearR[k]!, clearC[k]!);
    if (sheet.cellAttrs.size) sheet.cellAttrs.delete(clearR[k]! * 16384 + clearC[k]!);
    touched?.(clearR[k]!, clearC[k]!);
  }
  for (let k = 0; k < snap.rows.length; k++) {
    const r = snap.rows[k]!;
    const c = snap.cols[k]!;
    const t = snap.types[k]!;
    if (t === T_EMPTY) continue;
    const s = snap.styles[k]!;
    if (s) store.setStyle(r, c, s);
    const f = snap.formulas[k];
    if (f) {
      if ('follower' in f) {
        if (sheet.sharedGroups[-f.fid - 1] === f.follower) store.setFormulaId(r, c, f.fid);
        else {
          sheet.formulas.push({ text: f.text });
          store.setFormulaId(r, c, sheet.formulas.length);
        }
      } else {
        sheet.formulas.push({ ...f });
        store.setFormulaId(r, c, sheet.formulas.length);
      }
    }
    store.setValue(r, c, t, snap.pays[k]!);
    const a = snap.attrs[k];
    if (a !== undefined) sheet.cellAttrs.set(r * 16384 + c, a);
    touched?.(r, c);
  }
  sheet.touch();
}

/** Cells (row, col) recorded in a snapshot. */
export function forEachSnapCell(s: CellSnapshot, fn: (r: number, c: number) => void): void {
  for (let k = 0; k < s.rows.length; k++) fn(s.rows[k]!, s.cols[k]!);
}
