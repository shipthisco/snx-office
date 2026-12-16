/**
 * Formula templates: formulas copied down a column (B2*C2, B3*C3, ...) share one parsed AST.
 *
 * A formula's relative references are moved as if the formula sat at (BASE_ROW, BASE_COL); the resulting
 * text is the template key, parsed once. At evaluation (and dependency extraction) relative coordinates are
 * moved back by the formula's own offset (row - BASE_ROW, col - BASE_COL); absolute parts stay. A 100k-row
 * workbook with three formula columns keeps three ASTs instead of 300k.
 */
import type { RefSpec } from './refs';
import { MAX_COLS, MAX_ROWS } from './refs';
import { translateFormulaBy } from './rewrite';

export const BASE_ROW = 1 << 19;
export const BASE_COL = 1 << 13;

/** Template text for a formula at (row, col), or null when it cannot be expressed relative to the base. */
export function templateText(text: string, row: number, col: number): string | null {
  const t = translateFormulaBy(text, BASE_ROW - row, BASE_COL - col);
  // references that would leave the sheet when moved to the base position: keep the formula as written
  if (t.includes('#REF!') && !text.includes('#REF!')) return null;
  return t;
}

/**
 * Absolute bounds of a reference of a template evaluated with offset (dr, dc), normalised r1 <= r2,
 * c1 <= c2; null when it falls off the sheet.
 */
export function placeRef(spec: RefSpec, dr: number, dc: number): [number, number, number, number] | null {
  let r1 = spec.r1;
  let r2 = spec.r2;
  let c1 = spec.c1;
  let c2 = spec.c2;
  if (spec.kind !== 'cols' && (dr !== 0)) {
    if (!spec.ar1) r1 += dr;
    if (!spec.ar2) r2 += dr;
  }
  if (spec.kind !== 'rows' && (dc !== 0)) {
    if (!spec.ac1) c1 += dc;
    if (!spec.ac2) c2 += dc;
  }
  if (r1 > r2) [r1, r2] = [r2, r1];
  if (c1 > c2) [c1, c2] = [c2, c1];
  if (r1 < 0 || c1 < 0 || r2 >= MAX_ROWS || c2 >= MAX_COLS) return null;
  return [r1, c1, r2, c2];
}
