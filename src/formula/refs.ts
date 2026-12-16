/**
 * A1 reference helpers: column letters, reference specs (as produced by the tokenizer) and their text form.
 * All coordinates are 0-based.
 */
import type { CellAddress } from './types';

export const MAX_ROWS = 1048576;
export const MAX_COLS = 16384;

export type RefKind = 'cell' | 'area' | 'cols' | 'rows';

/** A reference as written in formula text. For 'cols' rows span the sheet, for 'rows' cols span the sheet. */
export interface RefSpec {
  kind: RefKind;
  /** Sheet as written (unquoted), or null for the formula's own sheet. */
  sheet: string | null;
  /** Second sheet of a 3D reference (Sheet1:Sheet3!A1); 3D refs evaluate to #REF!. */
  sheet2?: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  /** $-absolute flags. */
  ar1: boolean;
  ac1: boolean;
  ar2: boolean;
  ac2: boolean;
}

const colCache: string[] = [];

/** 0 -> "A", 25 -> "Z", 26 -> "AA". */
export function colToLetters(col: number): string {
  if (col < 702) {
    const hit = colCache[col];
    if (hit !== undefined) return hit;
  }
  let n = col + 1;
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = (n - m - 1) / 26;
  }
  if (col < 702) colCache[col] = s;
  return s;
}

/** "A" -> 0, "aa" -> 26. Returns -1 for invalid input. */
export function lettersToCol(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    const c = letters.charCodeAt(i) | 0x20; // lower-case
    if (c < 97 || c > 122) return -1;
    n = n * 26 + (c - 96);
  }
  return n - 1;
}

const PLAIN_SHEET = /^[A-Za-z_\\][A-Za-z0-9_.]*$/;
const LOOKS_LIKE_REF = /^(\$?[A-Za-z]{1,3}\$?\d+|R\d*C\d*|R|C|TRUE|FALSE)$/i;

/** Quote a sheet name for use in a formula when needed: My Sheet -> 'My Sheet'. */
export function quoteSheet(name: string): string {
  if (PLAIN_SHEET.test(name) && !LOOKS_LIKE_REF.test(name)) return name;
  return "'" + name.replace(/'/g, "''") + "'";
}

function cellText(row: number, col: number, ar: boolean, ac: boolean): string {
  return (ac ? '$' : '') + colToLetters(col) + (ar ? '$' : '') + (row + 1);
}

/** Format a reference spec back to A1 text (with sheet prefix when spec.sheet is set). */
export function formatRef(spec: RefSpec): string {
  let prefix = '';
  if (spec.sheet !== null) {
    if (spec.sheet2 === undefined) prefix = quoteSheet(spec.sheet);
    else {
      const both = spec.sheet + ':' + spec.sheet2;
      const plain = quoteSheet(spec.sheet) === spec.sheet && quoteSheet(spec.sheet2) === spec.sheet2;
      prefix = plain ? both : "'" + both.replace(/'/g, "''") + "'";
    }
    prefix += '!';
  }
  switch (spec.kind) {
    case 'cell':
      return prefix + cellText(spec.r1, spec.c1, spec.ar1, spec.ac1);
    case 'area':
      return prefix + cellText(spec.r1, spec.c1, spec.ar1, spec.ac1) + ':' + cellText(spec.r2, spec.c2, spec.ar2, spec.ac2);
    case 'cols':
      return prefix + (spec.ac1 ? '$' : '') + colToLetters(spec.c1) + ':' + (spec.ac2 ? '$' : '') + colToLetters(spec.c2);
    case 'rows':
      return prefix + (spec.ar1 ? '$' : '') + (spec.r1 + 1) + ':' + (spec.ar2 ? '$' : '') + (spec.r2 + 1);
  }
}

/** "B3" -> {row: 2, col: 1}; also accepts "$B$3". Returns null when invalid. */
export function parseCellText(text: string): { row: number; col: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(text);
  if (!m) return null;
  const col = lettersToCol(m[1]);
  const row = parseInt(m[2], 10) - 1;
  if (col < 0 || col >= MAX_COLS || row < 0 || row >= MAX_ROWS) return null;
  return { row, col };
}

/** "Sheet1!B3" or "B3" (with defaultSheet) -> CellAddress. Convenience for tests and callers. */
export function a1(text: string, defaultSheet = 'Sheet1'): CellAddress {
  const bang = text.lastIndexOf('!');
  let sheet = defaultSheet;
  let cell = text;
  if (bang >= 0) {
    sheet = text.slice(0, bang);
    if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
    cell = text.slice(bang + 1);
  }
  const rc = parseCellText(cell);
  if (!rc) throw new Error('Invalid cell reference: ' + text);
  return { sheet, row: rc.row, col: rc.col };
}

/** CellAddress -> "B3" (without sheet). */
export function addressToA1(addr: { row: number; col: number }): string {
  return colToLetters(addr.col) + (addr.row + 1);
}
