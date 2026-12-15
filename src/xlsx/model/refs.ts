/**
 * A1 reference helpers used by the model and the OOXML reader/writer: parsing cell refs and sqrefs,
 * translating relative references in formula text (shared formulas, fill), and the `_xlfn.` prefix
 * handling for newer functions. Small, allocation-light, no regex in the hot paths.
 */
import type { Range } from './types';

export const MAX_ROW = 1048575;
export const MAX_COL = 16383;

export function colName(col: number): string {
  let s = '';
  let n = col + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = (n - 1 - m) / 26;
  }
  return s;
}

/** "AB" -> 27. Returns -1 for invalid input. */
export function colIndex(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    let ch = letters.charCodeAt(i);
    if (ch >= 97) ch -= 32;
    if (ch < 65 || ch > 90) return -1;
    n = n * 26 + (ch - 64);
  }
  return n - 1;
}

export function cellRef(row: number, col: number): string {
  return colName(col) + (row + 1);
}

/** Parse "B12" / "$B$12" into 0-based row/col, or null. */
export function parseCellRef(ref: string): { row: number; col: number } | null {
  let i = 0;
  const n = ref.length;
  if (ref.charCodeAt(i) === 36) i++;
  let col = 0;
  const cs = i;
  for (; i < n; i++) {
    let ch = ref.charCodeAt(i);
    if (ch >= 97 && ch <= 122) ch -= 32;
    if (ch < 65 || ch > 90) break;
    col = col * 26 + (ch - 64);
  }
  if (i === cs || i - cs > 3) return null;
  if (ref.charCodeAt(i) === 36) i++;
  let row = 0;
  const rs = i;
  for (; i < n; i++) {
    const ch = ref.charCodeAt(i);
    if (ch < 48 || ch > 57) return null;
    row = row * 10 + (ch - 48);
  }
  if (i === rs || row < 1) return null;
  return { row: row - 1, col: col - 1 };
}

/** Parse "A1:B4" or "A1" into a Range (normalised). Whole columns/rows ("A:A", "3:3") are expanded. */
export function parseRange(ref: string): Range | null {
  const colon = ref.indexOf(':');
  if (colon < 0) {
    const c = parseCellRef(ref);
    return c ? { r1: c.row, c1: c.col, r2: c.row, c2: c.col } : null;
  }
  const a = ref.slice(0, colon).replace(/\$/g, '');
  const b = ref.slice(colon + 1).replace(/\$/g, '');
  if (/^[A-Za-z]+$/.test(a) && /^[A-Za-z]+$/.test(b)) {
    const c1 = colIndex(a), c2 = colIndex(b);
    return { r1: 0, c1: Math.min(c1, c2), r2: MAX_ROW, c2: Math.max(c1, c2) };
  }
  if (/^\d+$/.test(a) && /^\d+$/.test(b)) {
    const r1 = +a - 1, r2 = +b - 1;
    return { r1: Math.min(r1, r2), c1: 0, r2: Math.max(r1, r2), c2: MAX_COL };
  }
  const p = parseCellRef(a), q = parseCellRef(b);
  if (!p || !q) return null;
  return { r1: Math.min(p.row, q.row), c1: Math.min(p.col, q.col), r2: Math.max(p.row, q.row), c2: Math.max(p.col, q.col) };
}

export function formatRange(r: Range): string {
  const a = cellRef(r.r1, r.c1);
  return r.r1 === r.r2 && r.c1 === r.c2 ? a : a + ':' + cellRef(r.r2, r.c2);
}

/** "A1:B2 D4" -> ranges. */
export function parseSqref(sqref: string): Range[] {
  const out: Range[] = [];
  for (const part of sqref.trim().split(/\s+/)) {
    if (!part) continue;
    const r = parseRange(part);
    if (r) out.push(r);
  }
  return out;
}

export function formatSqref(ranges: Range[]): string {
  return ranges.map(formatRange).join(' ');
}

export function rangeContains(r: Range, row: number, col: number): boolean {
  return row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2;
}

export function rangesIntersect(a: Range, b: Range): boolean {
  return a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2;
}

// ---------------------------------------------------------------------------------------------
// Formula text reference translation
// ---------------------------------------------------------------------------------------------

function isIdentChar(ch: number): boolean {
  return (
    (ch >= 65 && ch <= 90) || (ch >= 97 && ch <= 122) || (ch >= 48 && ch <= 57) ||
    ch === 95 || ch === 46 || ch === 92 || ch === 36 || ch > 127
  );
}

/**
 * Shift the relative parts of every A1 reference in `formula` by (dr, dc). Absolute parts ($) stay.
 * References pushed off the sheet become #REF!. String literals, quoted sheet names, structured
 * references ([...]) and function names are left alone. Used to expand shared formulas and for fill.
 */
export function translateFormula(formula: string, dr: number, dc: number): string {
  if (dr === 0 && dc === 0) return formula;
  const n = formula.length;
  let out = '';
  let last = 0;
  let i = 0;
  while (i < n) {
    const ch = formula.charCodeAt(i);
    if (ch === 34 /* " */) {
      i++;
      while (i < n) {
        if (formula.charCodeAt(i) === 34) {
          if (formula.charCodeAt(i + 1) === 34) { i += 2; continue; }
          break;
        }
        i++;
      }
      i++;
      continue;
    }
    if (ch === 39 /* ' quoted sheet */) {
      i++;
      while (i < n) {
        if (formula.charCodeAt(i) === 39) {
          if (formula.charCodeAt(i + 1) === 39) { i += 2; continue; }
          break;
        }
        i++;
      }
      i++;
      continue;
    }
    if (ch === 91 /* [ */) {
      let depth = 1;
      i++;
      while (i < n && depth > 0) {
        const c = formula.charCodeAt(i);
        if (c === 91) depth++;
        else if (c === 93) depth--;
        i++;
      }
      continue;
    }
    if (isIdentChar(ch)) {
      // Token boundary: identifiers / refs start here.
      const start = i;
      while (i < n && isIdentChar(formula.charCodeAt(i))) i++;
      const end = i;
      const prev = start > 0 ? formula.charCodeAt(start - 1) : 0;
      // Part of a sheet-qualified name like Sheet1!A1 is fine; but '!' itself is not ident.
      const next = i < n ? formula.charCodeAt(i) : 0;
      if (next === 40 /* ( function */ || next === 33 /* ! sheet name */) continue;
      // Range with colon: A1:B2, A:A, 1:3 — translate each side independently.
      const token = formula.slice(start, end);
      const rep = translateToken(token, dr, dc, prev, next);
      if (rep !== null) {
        out += formula.slice(last, start) + rep;
        last = end;
      }
      continue;
    }
    i++;
  }
  return last === 0 ? formula : out + formula.slice(last);
}

/** Translate one identifier-like token; null = leave unchanged. */
function translateToken(tok: string, dr: number, dc: number, prev: number, next: number): string | null {
  // Cell reference: $?LETTERS$?DIGITS
  let i = 0;
  const n = tok.length;
  const colAbs = tok.charCodeAt(0) === 36;
  if (colAbs) i++;
  const ls = i;
  while (i < n) {
    const c = tok.charCodeAt(i) | 32;
    if (c < 97 || c > 122) break;
    i++;
  }
  const letters = tok.slice(ls, i);
  const rowAbs = tok.charCodeAt(i) === 36;
  if (rowAbs) i++;
  const ds = i;
  while (i < n) {
    const c = tok.charCodeAt(i);
    if (c < 48 || c > 57) break;
    i++;
  }
  const digits = tok.slice(ds, i);
  if (i !== n) return null;
  const isColon = (x: number): boolean => x === 58;
  if (letters && digits && letters.length <= 3) {
    let col = colIndex(letters);
    let row = +digits - 1;
    if (col < 0 || col > MAX_COL || row < 0 || row > MAX_ROW) return null;
    if (!colAbs) col += dc;
    if (!rowAbs) row += dr;
    if (col < 0 || col > MAX_COL || row < 0 || row > MAX_ROW) return '#REF!';
    return (colAbs ? '$' : '') + colName(col) + (rowAbs ? '$' : '') + (row + 1);
  }
  // Whole column A:A (only when adjacent to ':').
  if (letters && !digits && !rowAbs && letters.length <= 3 && (isColon(prev) || isColon(next))) {
    let col = colIndex(letters);
    if (col < 0 || col > MAX_COL) return null;
    if (!colAbs) col += dc;
    if (col < 0 || col > MAX_COL) return '#REF!';
    return (colAbs ? '$' : '') + colName(col);
  }
  // Whole row 1:1 — token is $?digits (letters empty; rowAbs flag read the '$').
  if (!letters && digits && (isColon(prev) || isColon(next))) {
    const abs = colAbs || rowAbs;
    let row = +digits - 1;
    if (!abs) row += dr;
    if (row < 0 || row > MAX_ROW) return '#REF!';
    return (abs ? '$' : '') + (row + 1);
  }
  return null;
}

// ---------------------------------------------------------------------------------------------
// _xlfn. future-function prefixes
// ---------------------------------------------------------------------------------------------

/** Functions newer than Excel 2007 that must be written with the _xlfn. prefix. */
const FUTURE_FUNCTIONS = new Set(
  (
    'ACOT ACOTH AGGREGATE ARABIC BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT ' +
    'BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV ' +
    'CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH ' +
    'COVARIANCE.P COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST ' +
    'F.DIST.RT F.INV F.INV.RT F.TEST FILTER FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT ' +
    'FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV ' +
    'GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ' +
    'ISFORMULA ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL ' +
    'MUNIT NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC ' +
    'PERCENTILE.INC PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST QUARTILE.EXC QUARTILE.INC ' +
    'RANDARRAY RANK.AVG RANK.EQ REDUCE RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORT SORTBY STDEV.P ' +
    'STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN ' +
    'TEXTSPLIT TOCOL TOROW UNICHAR UNICODE UNIQUE VALUETOTEXT ARRAYTOTEXT VAR.P VAR.S VSTACK WEIBULL.DIST ' +
    'WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST STOCKHISTORY IMAGE ISOMITTED'
  ).split(' ')
);
/** Functions that additionally need the worksheet namespace (_xlfn._xlws.). */
const XLWS_FUNCTIONS = new Set(['FILTER', 'SORT']);

/** Remove _xlfn. / _xlws. prefixes (LAMBDA _xlpm. parameter prefixes are kept) for display and evaluation. */
export function stripFuturePrefixes(formula: string): string {
  if (formula.indexOf('_xl') < 0) return formula;
  return formula.replace(/_xlfn\.|_xlws\./g, (m, off: number) => (inString(formula, off) ? m : ''));
}

/** Add _xlfn. prefixes before future functions so Excel does not show #NAME?. */
export function addFuturePrefixes(formula: string): string {
  if (!/[A-Za-z]/.test(formula)) return formula;
  return formula.replace(/(^|[^A-Za-z0-9_.!\]])([A-Za-z][A-Za-z0-9.]*)\(/g, (m, pre: string, name: string, off: number) => {
    const up = name.toUpperCase();
    if (!FUTURE_FUNCTIONS.has(up) || inString(formula, off + pre.length)) return m;
    return pre + (XLWS_FUNCTIONS.has(up) ? '_xlfn._xlws.' : '_xlfn.') + name + '(';
  });
}

/** True when offset `at` lies inside a "string literal" of the formula. */
function inString(formula: string, at: number): boolean {
  let q = false;
  for (let i = 0; i < at; i++) if (formula.charCodeAt(i) === 34) q = !q;
  return q;
}
