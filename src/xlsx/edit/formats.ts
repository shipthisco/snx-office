/**
 * Pure formatting helpers: number-format presets, increase/decrease decimals, border presets and
 * cell-format derivation with memoisation (so formatting 100k cells interns each new format once).
 */
import type { Border, BorderEdge, Range, StylePatch, StyleSheet, Xf } from '../model';

export interface NumFmtPreset {
  id: string;
  label: string;
  code: string;
}

export const NUMBER_FORMATS: NumFmtPreset[] = [
  { id: 'general', label: 'General', code: 'General' },
  { id: 'number', label: 'Number', code: '#,##0.00' },
  { id: 'currency', label: 'Currency', code: '"$"#,##0.00' },
  { id: 'accounting', label: 'Accounting', code: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)' },
  { id: 'shortDate', label: 'Short date', code: 'm/d/yyyy' },
  { id: 'longDate', label: 'Long date', code: 'dddd, mmmm d, yyyy' },
  { id: 'time', label: 'Time', code: 'h:mm:ss AM/PM' },
  { id: 'percent', label: 'Percentage', code: '0.00%' },
  { id: 'fraction', label: 'Fraction', code: '# ?/?' },
  { id: 'scientific', label: 'Scientific', code: '0.00E+00' },
  { id: 'text', label: 'Text', code: '@' },
];

export const COMMA_STYLE = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)';

/** Preset id matching a format code ('custom' when none does). */
export function presetFor(code: string): string {
  if (code === '' || code.toLowerCase() === 'general') return 'general';
  return NUMBER_FORMATS.find((p) => p.code === code)?.id ?? 'custom';
}

/** Split a format code into sections at top-level ';' (quotes, escapes and [..] respected). */
function sections(code: string): string[] {
  const out: string[] = [];
  let cur = '';
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!;
    if (ch === '"') {
      const j = code.indexOf('"', i + 1);
      const end = j < 0 ? code.length : j + 1;
      cur += code.slice(i, end);
      i = end - 1;
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      cur += code.slice(i, i + 2);
      i++;
    } else if (ch === '[') {
      const j = code.indexOf(']', i);
      const end = j < 0 ? code.length : j + 1;
      cur += code.slice(i, end);
      i = end - 1;
    } else if (ch === ';') {
      out.push(cur);
      cur = '';
    } else cur += ch;
  }
  out.push(cur);
  return out;
}

/** Index map of chars that are format tokens (not inside quotes/escapes/brackets). */
function tokenMask(sec: string): boolean[] {
  const mask = new Array<boolean>(sec.length).fill(false);
  for (let i = 0; i < sec.length; i++) {
    const ch = sec[i]!;
    if (ch === '"') {
      const j = sec.indexOf('"', i + 1);
      i = j < 0 ? sec.length : j;
    } else if (ch === '\\' || ch === '_' || ch === '*') i++;
    else if (ch === '[') {
      const j = sec.indexOf(']', i);
      i = j < 0 ? sec.length : j;
    } else mask[i] = true;
  }
  return mask;
}

function isDigit(ch: string): boolean {
  return ch === '0' || ch === '#' || ch === '?';
}

function shiftSection(sec: string, delta: number): string {
  const mask = tokenMask(sec);
  if (/[dmyhs]/i.test(sec.split('').filter((_, i) => mask[i]).join('').replace(/E[+-]/gi, ''))) return sec;
  let point = -1;
  let lastDigit = -1;
  for (let i = 0; i < sec.length; i++) {
    if (!mask[i]) continue;
    const ch = sec[i]!;
    if (ch === '.' && point < 0) point = i;
    else if (isDigit(ch) && point < 0) lastDigit = i;
    else if (ch === 'E' || ch === 'e') break;
  }
  if (point >= 0) {
    let end = point + 1;
    while (end < sec.length && mask[end] && isDigit(sec[end]!)) end++;
    const n = end - point - 1;
    if (delta > 0) return sec.slice(0, end) + '0' + sec.slice(end);
    if (n <= 1) return sec.slice(0, point) + sec.slice(end);
    return sec.slice(0, end - 1) + sec.slice(end);
  }
  if (delta > 0 && lastDigit >= 0) return sec.slice(0, lastDigit + 1) + '.0' + sec.slice(lastDigit + 1);
  return sec;
}

/** Add (delta > 0) or remove one decimal place. `sample` decides the start for General. */
export function changeDecimals(code: string, delta: number, sample: number | null = null): string {
  if (code === '' || code.toLowerCase() === 'general') {
    let n = 0;
    if (sample !== null && Number.isFinite(sample)) {
      const s = String(+sample.toPrecision(10));
      const e = s.indexOf('e');
      if (e < 0) n = s.includes('.') ? s.length - s.indexOf('.') - 1 : 0;
    }
    n = Math.max(0, n + delta);
    return n === 0 ? '0' : '0.' + '0'.repeat(n);
  }
  if (code === '@') return code;
  return sections(code).map((s) => shiftSection(s, delta)).join(';');
}

// ----- borders -------------------------------------------------------------------------------

export type BorderPreset = 'all' | 'outer' | 'inner' | 'top' | 'bottom' | 'left' | 'right' | 'none' | 'thickOuter' | 'doubleBottom';

export const BORDER_PRESETS: { id: BorderPreset; label: string }[] = [
  { id: 'all', label: 'All borders' },
  { id: 'outer', label: 'Outside borders' },
  { id: 'thickOuter', label: 'Thick outside borders' },
  { id: 'inner', label: 'Inside borders' },
  { id: 'top', label: 'Top border' },
  { id: 'bottom', label: 'Bottom border' },
  { id: 'doubleBottom', label: 'Double bottom border' },
  { id: 'left', label: 'Left border' },
  { id: 'right', label: 'Right border' },
  { id: 'none', label: 'No border' },
];

/**
 * Border patch for cell (r, c) inside `range` for a preset. undefined = leave the cell alone,
 * null = remove all borders.
 */
export function borderPatch(preset: BorderPreset, range: Range, r: number, c: number, edge: BorderEdge): Partial<Border> | null | undefined {
  const top = r === range.r1;
  const bottom = r === range.r2;
  const left = c === range.c1;
  const right = c === range.c2;
  const p: Partial<Border> = {};
  switch (preset) {
    case 'none':
      return null;
    case 'all':
      return { top: edge, bottom: edge, left: edge, right: edge };
    case 'outer':
    case 'thickOuter': {
      const e = preset === 'thickOuter' ? { ...edge, style: 'thick' as const } : edge;
      if (top) p.top = e;
      if (bottom) p.bottom = e;
      if (left) p.left = e;
      if (right) p.right = e;
      break;
    }
    case 'inner':
      if (!top) p.top = edge;
      if (!bottom) p.bottom = edge;
      if (!left) p.left = edge;
      if (!right) p.right = edge;
      break;
    case 'top':
      if (top) p.top = edge;
      break;
    case 'bottom':
      if (bottom) p.bottom = edge;
      break;
    case 'doubleBottom':
      if (bottom) p.bottom = { ...edge, style: 'double' };
      break;
    case 'left':
      if (left) p.left = edge;
      break;
    case 'right':
      if (right) p.right = edge;
      break;
  }
  return Object.keys(p).length ? p : undefined;
}

// ----- derivation ----------------------------------------------------------------------------

/** Memoised `styles.derive(xf, patch)` for one operation. */
export function deriver(styles: StyleSheet, patch: StylePatch): (xf: number) => number {
  const memo = new Map<number, number>();
  return (xf) => {
    let out = memo.get(xf);
    if (out === undefined) {
      out = styles.derive(xf, patch);
      memo.set(xf, out);
    }
    return out;
  };
}

/** Cell format with quotePrefix set/cleared (StylePatch has no field for it). */
export function withQuotePrefix(styles: StyleSheet, xf: number, on: boolean): number {
  const x = styles.cellXfs.items[xf] ?? styles.cellXfs.items[0]!;
  if (!!x.quotePrefix === on) return xf;
  const next: Xf = { ...x, quotePrefix: on || undefined };
  return styles.internXf(next);
}

/** The cell format resolved for display, without the parts a patch does not touch. */
export function sameFormat(styles: StyleSheet, a: number, b: number): boolean {
  return a === b || JSON.stringify(styles.cellXfs.items[a]) === JSON.stringify(styles.cellXfs.items[b]);
}
