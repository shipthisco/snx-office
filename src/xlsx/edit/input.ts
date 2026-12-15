/**
 * Typed-input parsing: decides what a string typed into a cell becomes (formula, number with an
 * implied format, date, boolean, error, text) the way Excel does for en-US. Pure, no DOM.
 */
import { FormulaError, type FormulaErrorCode, type Scalar } from '../../formula/types';
import { parseDateTimeText } from '../../formula/dates';
import { tokenize, type Token } from '../../formula/tokenizer';

export type ParsedInput =
  | { kind: 'empty' }
  | { kind: 'formula'; formula: string }
  | { kind: 'value'; value: Scalar; numFmt?: string; quotePrefix?: boolean };

export interface InputOptions {
  /** Number format code of the target cell (implicit formats only apply to General cells). */
  currentFmt?: string;
  date1904?: boolean;
}

const ERRORS: readonly FormulaErrorCode[] = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!'];

// sign, currency, (digits with thousands | digits) decimals, exponent, percent; optional parentheses for negatives
const RE_NUMBER = /^([+-])?(\()?\s*([$€£¥])?\s*([+-])?((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[eE]([+-]?\d+))?\s*(%)?\s*(\))?$/;

/** Parse what the user typed into a cell. */
export function parseInput(text: string, opts: InputOptions = {}): ParsedInput {
  if (text === '') return { kind: 'empty' };
  const fmt = opts.currentFmt ?? 'General';
  if (text.startsWith("'")) return { kind: 'value', value: text.slice(1), quotePrefix: true };
  if (fmt === '@') return { kind: 'value', value: text };
  if (text.length > 1 && text.startsWith('=')) return { kind: 'formula', formula: normalizeFormula(text.slice(1)) };
  const t = text.trim();
  if (t === '') return { kind: 'value', value: text };
  const up = t.toUpperCase();
  if (up === 'TRUE' || up === 'FALSE') return { kind: 'value', value: up === 'TRUE' };
  const err = ERRORS.find((e) => e === up);
  if (err) return { kind: 'value', value: new FormulaError(err) };

  const general = isGeneral(fmt);
  const num = parseNumberText(t);
  if (num) {
    return general && num.fmt ? { kind: 'value', value: num.value, numFmt: num.fmt } : { kind: 'value', value: num.value };
  }
  // "+A1" / "-A1*2" are formulas in Excel.
  if ((t[0] === '+' || t[0] === '-') && t.length > 1 && looksLikeFormula(t)) return { kind: 'formula', formula: normalizeFormula(t) };
  const date = parseDateInput(t, opts.date1904 ?? false);
  if (date) return isDateLike(fmt) ? { kind: 'value', value: date.value } : { kind: 'value', value: date.value, numFmt: date.fmt };
  return { kind: 'value', value: text };
}

function isGeneral(fmt: string): boolean {
  return fmt === '' || fmt.toLowerCase() === 'general';
}

function isDateLike(fmt: string): boolean {
  const f = fmt.replace(/"[^"]*"|\\.|\[[^\]]*\]/g, '').toLowerCase();
  return /[dyhs]/.test(f) || /(^|[^0#?])m/.test(f);
}

/** A typed number with the format Excel would infer ("$1,200" -> currency, "5%" -> percent...). */
export function parseNumberText(t: string): { value: number; fmt?: string } | null {
  const m = RE_NUMBER.exec(t);
  if (!m) return null;
  const [, sign1, open, cur, sign2, body, exp, pct, close] = m;
  if (!!open !== !!close) return null;
  if (sign1 && sign2) return null;
  let v = parseFloat(body!.replace(/,/g, '') + (exp !== undefined ? 'e' + exp : ''));
  if (!Number.isFinite(v)) return null;
  const neg = sign1 === '-' || sign2 === '-' || !!open;
  if (neg) v = -v;
  const dot = body!.indexOf('.');
  const decimals = dot >= 0 ? body!.length - dot - 1 : 0;
  const thousands = body!.includes(',');
  let fmt: string | undefined;
  if (pct) {
    v /= 100;
    fmt = decimals > 0 ? '0.00%' : '0%';
  } else if (cur) {
    const sym = `"${cur}"`;
    const d = decimals > 0 ? '#,##0.00' : '#,##0';
    fmt = `${sym}${d}_);\\(${sym}${d}\\)`;
  } else if (exp !== undefined) {
    fmt = '0.00E+00';
  } else if (thousands) {
    fmt = decimals > 0 ? '#,##0.00' : '#,##0';
  } else if (open) {
    fmt = decimals > 0 ? '#,##0.00_);(#,##0.00)' : '#,##0_);(#,##0)';
  }
  // Avoid -0.
  if (v === 0) v = 0;
  return { value: v, fmt };
}

/** A typed date/time: serial (in the workbook's date system) plus the display format to apply. */
export function parseDateInput(t: string, date1904 = false): { value: number; fmt: string } | null {
  // Plain numbers were handled before; only accept text with a date/time separator or a month name.
  if (!/[/:-]|[a-z]{3}/i.test(t)) return null;
  const serial = parseDateTimeText(t);
  if (serial === null || serial < 0) return null;
  const hasTime = /\d:\d/.test(t);
  const hasDate = serial >= 1 || /[/-]|[a-z]{3}/i.test(t.replace(/\s*[ap]m?$/i, ''));
  let fmt: string;
  if (hasDate && hasTime) fmt = 'm/d/yyyy h:mm';
  else if (hasTime) {
    const ampm = /[ap]m?$/i.test(t.trim());
    const secs = /\d:\d+:\d/.test(t);
    fmt = ampm ? (secs ? 'h:mm:ss AM/PM' : 'h:mm AM/PM') : secs ? 'h:mm:ss' : 'h:mm';
  } else if (/^[a-z]{3,9}\.? \d{1,2},? \d{2,4}$/i.test(t) || /^\d{1,2}[- ][a-z]{3,9}[- ,]+\d{2,4}$/i.test(t)) fmt = 'd-mmm-yy';
  else fmt = 'm/d/yyyy';
  let value = serial;
  if (date1904 && hasDate) value -= 1462;
  if (value < 0) return null; // before the 1904 epoch: stays text
  return { value, fmt };
}

function looksLikeFormula(t: string): boolean {
  try {
    const toks = tokenize(t);
    return toks.some((k) => k.type === 'ref' || k.type === 'func' || k.type === 'name');
  } catch {
    return false;
  }
}

/**
 * Tidy formula text the way Excel does on entry: upper-case function names, references and booleans,
 * and close unbalanced parentheses. Strings and sheet names are left alone.
 */
export function normalizeFormula(f: string): string {
  let toks: Token[];
  try {
    toks = tokenize(f);
  } catch {
    return closeParens(f);
  }
  let out = '';
  let last = 0;
  for (const tk of toks) {
    let rep: string | null = null;
    const raw = f.slice(tk.start, tk.end);
    if (tk.type === 'func' || tk.type === 'bool') rep = raw.toUpperCase();
    else if (tk.type === 'ref') {
      const bang = raw.lastIndexOf('!');
      rep = bang >= 0 ? raw.slice(0, bang + 1) + raw.slice(bang + 1).toUpperCase() : raw.toUpperCase();
    }
    if (rep !== null && rep !== raw) {
      out += f.slice(last, tk.start) + rep;
      last = tk.end;
    }
  }
  out += f.slice(last);
  return closeParens(out);
}

function closeParens(f: string): string {
  let depth = 0;
  let inStr = false;
  let inQuote = false;
  for (let i = 0; i < f.length; i++) {
    const ch = f[i];
    if (inStr) {
      if (ch === '"') inStr = false;
    } else if (inQuote) {
      if (ch === "'") inQuote = false;
    } else if (ch === '"') inStr = true;
    else if (ch === "'") inQuote = true;
    else if (ch === '(') depth++;
    else if (ch === ')') depth--;
  }
  if (inStr) f += '"';
  return depth > 0 ? f + ')'.repeat(depth) : f;
}
