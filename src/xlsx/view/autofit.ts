/**
 * Automatic row heights, like Excel: a row without a custom (manual) height grows to fit wrapped text and
 * large fonts, and shrinks back when they go away.
 *
 *  - fitRows(): after a format change (wrap, font size / face) on some rows.
 *  - fitRowsOnLoad(): once per sheet when first shown, for rows the file stores no height for (files
 *    written by libraries rarely contain heights). Only cells whose format or rich runs can make a row
 *    taller are considered, so typical large sheets cost one pass over the cell store and no measuring.
 */
import type { Sheet } from '../model';
import { T_STR } from '../model';
import { pxToPt } from './axis';
import { autofitSize } from './interact';
import type { SheetView } from './sheetView';

/** Rows considered per call: beyond this the cost is not worth an interactive pause. */
const MAX_FIT_ROWS = 5000;

/** True when the row's height is under automatic control. */
function isAutoRow(sheet: Sheet, row: number): boolean {
  const p = sheet.rows.get(row);
  return !p || (!p.customHeight && !p.hidden);
}

/**
 * Fit the given rows (on the view's current sheet). `shrink`: also reduce heights that are larger than
 * the content needs (after a format change; not on load, where a stored height wins). Returns rows changed.
 */
export function fitRows(view: SheetView, rows: Iterable<number>, shrink = true): number {
  const sheet = view.sheet;
  let changed = 0;
  let n = 0;
  view.invalidateLayout();
  for (const r of rows) {
    if (++n > MAX_FIT_ROWS) break;
    if (!isAutoRow(sheet, r)) continue;
    const px = autofitSize(view, 'row', r);
    const cur = view.rows.size(r);
    if (Math.abs(px - cur) < 1) continue;
    if (px < cur && !shrink) continue;
    if (px <= view.rows.def) sheet.rows.set(r, { ht: undefined });
    else sheet.rows.set(r, { ht: pxToPt(px) });
    changed++;
  }
  if (changed) view.invalidateLayout();
  return changed;
}

const fitted = new WeakSet<Sheet>();

/** First display of a sheet: grow rows without a stored height whose content needs more room. */
export function fitRowsOnLoad(view: SheetView): void {
  const sheet = view.sheet;
  if (fitted.has(sheet)) return;
  fitted.add(sheet);
  const styles = sheet.ctx.styles;
  const strings = sheet.ctx.strings;
  const baseSz = styles.resolve(0).font.sz ?? 11;
  // per format: may this format make a row taller than the default?
  const tall = new Map<number, boolean>();
  const tallXf = (xf: number): boolean => {
    let t = tall.get(xf);
    if (t === undefined) {
      const st = styles.resolve(xf);
      t = st.alignment.wrapText === true || (st.font.sz ?? baseSz) > baseSz + 0.5 || (st.alignment.textRotation ?? 0) !== 0;
      tall.set(xf, t);
    }
    return t;
  };
  const rows = new Set<number>();
  sheet.cells.forEachRowMajor((r, c, b, i) => {
    if (rows.has(r) || rows.size >= MAX_FIT_ROWS) return;
    const xf = b.s && b.s[i] ? b.s[i]! : 0;
    let hit = xf !== 0 && tallXf(xf);
    if (!hit && b.t[i] === T_STR) {
      const runs = strings.runs(b.n[i]!);
      if (runs) hit = runs.some((x) => (x.font?.sz ?? baseSz) > baseSz + 0.5);
    }
    if (hit && (sheet.rows.get(r)?.ht === undefined) && isAutoRow(sheet, r)) rows.add(r);
    void c;
  });
  if (rows.size) fitRows(view, rows, false);
}
