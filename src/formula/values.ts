/**
 * Runtime values and Excel coercion rules shared by the evaluator and function library.
 */
import { FormulaError, type FormulaErrorCode, type Scalar } from './types';
import { parseDateTimeText, toSystemSerial } from './dates';

/** A rectangular reference to cells of one sheet (canonical sheet name), 0-based inclusive bounds. */
export class Ref {
  constructor(
    public readonly sheet: string,
    public readonly r1: number,
    public readonly c1: number,
    public readonly r2: number,
    public readonly c2: number,
  ) {}
  get rows(): number {
    return this.r2 - this.r1 + 1;
  }
  get cols(): number {
    return this.c2 - this.c1 + 1;
  }
  get isCell(): boolean {
    return this.r1 === this.r2 && this.c1 === this.c2;
  }
}

/** 2D array value, row-major: arr[row][col]. Always at least 1x1. */
export type Matrix = Scalar[][];

/** Anything an expression can evaluate to. */
export type Value = Scalar | Matrix | Ref;

const errorCache = new Map<FormulaErrorCode, FormulaError>();
/** Shared FormulaError instance for a code (avoid allocating errors in hot paths). */
export function err(code: FormulaErrorCode): FormulaError {
  let e = errorCache.get(code);
  if (!e) {
    e = new FormulaError(code);
    errorCache.set(code, e);
  }
  return e;
}

export const ERR = {
  DIV0: err('#DIV/0!'),
  NA: err('#N/A'),
  NAME: err('#NAME?'),
  NULL: err('#NULL!'),
  NUM: err('#NUM!'),
  REF: err('#REF!'),
  VALUE: err('#VALUE!'),
  CALC: err('#CALC!'),
  CIRC: err('#CIRC!'),
  SPILL: err('#SPILL!'),
} as const;

export function isError(v: unknown): v is FormulaError {
  return v instanceof FormulaError;
}

export function isMatrix(v: Value): v is Matrix {
  return Array.isArray(v);
}

export function isRef(v: Value): v is Ref {
  return v instanceof Ref;
}

const NUMERIC_TEXT = /^([+-])?\s*\$?\s*((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)(?:[eE]([+-]?\d+))?\s*(%?)$/;

/** Excel's text->number coercion ("1,000", "$5", "50%", "1e3", dates, times). null when not numeric. */
export function parseNumericText(text: string): number | null {
  const s = text.trim();
  if (s === '') return null;
  const m = NUMERIC_TEXT.exec(s);
  if (m) {
    let n = parseFloat(m[2].replace(/,/g, '') + (m[3] !== undefined ? 'e' + m[3] : ''));
    if (m[1] === '-') n = -n;
    if (m[4] === '%') n /= 100;
    return Number.isFinite(n) ? n : null;
  }
  const d = parseDateTimeText(s);
  if (d === null || d < 1) return d; // times of day are system-independent
  const sys = toSystemSerial(d);
  return Number.isNaN(sys) ? null : sys;
}

/** Coerce a scalar to a number for arithmetic. Blank -> 0, booleans -> 1/0, numeric text -> number. */
export function toNumber(v: Scalar): number | FormulaError {
  if (typeof v === 'number') return v;
  if (v === null) return 0;
  if (typeof v === 'boolean') return v ? 1 : 0;
  if (typeof v === 'string') {
    const n = parseNumericText(v);
    return n === null ? ERR.VALUE : n;
  }
  return v;
}

/** Excel "General" text form of a number (15 significant digits, E notation for very large/small). */
export function numberToText(n: number): string {
  if (Number.isInteger(n) && Math.abs(n) < 1e15) return String(n);
  if (n === 0) return '0';
  const p = Number(n.toPrecision(15));
  const abs = Math.abs(p);
  if (abs >= 1e-9 && abs < 1e15) {
    let s = String(p);
    if (s.includes('e')) s = p.toFixed(20).replace(/\.?0+$/, '');
    return s;
  }
  const [mant, exp] = p.toExponential().split('e');
  const e = parseInt(exp, 10);
  const mantissa = String(Number(Number(mant).toPrecision(15)));
  return mantissa + 'E' + (e < 0 ? '-' : '+') + String(Math.abs(e)).padStart(2, '0');
}

/** Coerce a scalar to text. Blank -> "", TRUE -> "TRUE". */
export function toText(v: Scalar): string | FormulaError {
  if (typeof v === 'string') return v;
  if (typeof v === 'number') return numberToText(v);
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return v;
}

/** Coerce a scalar to boolean. Numbers: non-zero; text: "TRUE"/"FALSE" only. */
export function toBoolean(v: Scalar): boolean | FormulaError {
  if (typeof v === 'boolean') return v;
  if (typeof v === 'number') return v !== 0;
  if (v === null) return false;
  if (typeof v === 'string') {
    const up = v.toUpperCase();
    if (up === 'TRUE') return true;
    if (up === 'FALSE') return false;
    return ERR.VALUE;
  }
  return v;
}

/** Sanitise a numeric result: NaN/Infinity -> #NUM!. */
export function num(n: number): number | FormulaError {
  return Number.isFinite(n) ? n : ERR.NUM;
}

function typeRank(v: Scalar): number {
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return 1;
  return 2; // boolean
}

/** Numbers equal to 15 significant digits compare equal (Excel shows 0.1+0.2=0.3 as TRUE). */
function numCompare(a: number, b: number): number {
  if (a === b) return 0;
  const scale = Math.max(Math.abs(a), Math.abs(b));
  if (Math.abs(a - b) <= scale * 1e-15) return 0;
  return a < b ? -1 : 1;
}

/**
 * Excel comparison: numbers < text < booleans; text is case-insensitive; blank compares as 0 / "" / FALSE
 * depending on the other operand. Returns -1/0/1, or an error if either side is an error.
 */
export function compareScalars(a: Scalar, b: Scalar): number | FormulaError {
  if (a instanceof FormulaError) return a;
  if (b instanceof FormulaError) return b;
  if (a === null && b === null) return 0;
  if (a === null) a = typeof b === 'number' ? 0 : typeof b === 'string' ? '' : false;
  if (b === null) b = typeof a === 'number' ? 0 : typeof a === 'string' ? '' : false;
  const ra = typeRank(a);
  const rb = typeRank(b);
  if (ra !== rb) return ra < rb ? -1 : 1;
  if (typeof a === 'number') return numCompare(a, b as number);
  if (typeof a === 'string') {
    const x = a.toLowerCase();
    const y = (b as string).toLowerCase();
    return x === y ? 0 : x < y ? -1 : 1;
  }
  return a === b ? 0 : a ? 1 : -1;
}

/** Strict scalar identity (used for change detection). */
export function sameScalar(a: Scalar, b: Scalar): boolean {
  if (a === b) return true;
  if (a instanceof FormulaError && b instanceof FormulaError) return a.code === b.code;
  if (typeof a === 'number' && typeof b === 'number') return Number.isNaN(a) && Number.isNaN(b);
  return false;
}
