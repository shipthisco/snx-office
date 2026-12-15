/**
 * Helpers for writing functions with Excel's argument rules.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, parseNumericText, toBoolean, type Matrix, type Value } from '../values';
import type { FnContext } from './registry';
import type { RangeStats } from '../aggcache';

/**
 * Shape a value the way an operator would see it: single-cell refs are read, multi-cell refs become arrays in
 * array context and use implicit intersection otherwise. Useful inside lazy functions.
 */
export function operandValue(v: Value, ctx: FnContext): Scalar | Matrix {
  if (v instanceof Ref) {
    if (v.isCell) return ctx.cell(v.sheet, v.r1, v.c1);
    return ctx.arrayMode ? ctx.matrix(v) : ctx.scalar(v);
  }
  return v;
}

export interface NumberScanOptions {
  /** COUNT-style: errors are skipped instead of returned; unparsable direct text is skipped. */
  ignoreErrors?: boolean;
  /** "A" variants (AVERAGEA, MAXA, COUNTA-like): in refs/arrays text counts as 0 and booleans as 1/0. */
  aMode?: boolean;
}

/**
 * Visit numbers in aggregate-function arguments per Excel rules:
 *  - direct scalar args: numbers; booleans as 1/0; numeric text coerced (else #VALUE!); missing/blank skipped
 *  - refs and arrays: only numbers (unless aMode); text, booleans and blanks are ignored
 *  - errors anywhere propagate (first one is returned) unless ignoreErrors.
 * Returns the error to propagate, or null.
 */
export function forEachNumber(
  args: Value[],
  ctx: FnContext,
  fn: (n: number) => void,
  opts: NumberScanOptions = {},
): FormulaError | null {
  let error: FormulaError | null = null;
  const visitMulti = (x: Scalar): boolean => {
    if (typeof x === 'number') fn(x);
    else if (x instanceof FormulaError) {
      if (!opts.ignoreErrors) {
        error = x;
        return false;
      }
    } else if (opts.aMode && x !== null) {
      fn(typeof x === 'boolean' ? (x ? 1 : 0) : 0);
    }
    return true;
  };
  for (const a of args) {
    if (a instanceof Ref || Array.isArray(a)) {
      ctx.forEach(a, visitMulti);
      if (error) return error;
      continue;
    }
    if (typeof a === 'number') fn(a);
    else if (typeof a === 'boolean') fn(a ? 1 : 0);
    else if (typeof a === 'string') {
      const n = parseNumericText(a);
      if (n !== null) fn(n);
      else if (!opts.ignoreErrors) return ERR.VALUE;
    } else if (a instanceof FormulaError) {
      if (!opts.ignoreErrors) return a;
    }
  }
  return null;
}

/** Collect numbers from aggregate args (see forEachNumber) into an array, or return the error. */
export function collectNumbers(args: Value[], ctx: FnContext, opts: NumberScanOptions = {}): number[] | FormulaError {
  const out: number[] = [];
  const e = forEachNumber(args, ctx, (n) => out.push(n), opts);
  return e ?? out;
}

/**
 * Visit logical values for AND/OR/XOR: direct args coerced with toBoolean (text other than TRUE/FALSE -> #VALUE!);
 * in refs/arrays booleans and numbers count, text and blanks are ignored. Returns error or count of values seen.
 */
export function forEachLogical(args: Value[], ctx: FnContext, fn: (b: boolean) => void): FormulaError | number {
  let count = 0;
  let error: FormulaError | null = null;
  for (const a of args) {
    if (a instanceof Ref || Array.isArray(a)) {
      ctx.forEach(a, (x) => {
        if (typeof x === 'boolean' || typeof x === 'number') {
          fn(typeof x === 'boolean' ? x : x !== 0);
          count++;
        } else if (x instanceof FormulaError) {
          error = x;
          return false;
        }
        return true;
      });
      if (error) return error;
      continue;
    }
    if (a === null) continue;
    const b = toBoolean(a);
    if (b instanceof FormulaError) return b;
    fn(b);
    count++;
  }
  return count;
}

/** First error found in a list of scalars, or null. */
export function firstError(...xs: Scalar[]): FormulaError | null {
  for (const x of xs) if (x instanceof FormulaError) return x;
  return null;
}

/**
 * Fold aggregate args, using the engine's per-pass range cache for range references (so thousands of
 * formulas over the same range, or running totals, cost O(1) each). `onStats` receives cached range
 * aggregates; everything else goes through forEachNumber with `fn`. Returns the error to propagate or null.
 */
export function foldNumbers(
  args: Value[],
  ctx: FnContext,
  fn: (n: number) => void,
  onStats: (s: RangeStats) => FormulaError | null,
  opts: NumberScanOptions = {},
): FormulaError | null {
  if (!ctx.rangeStats) return forEachNumber(args, ctx, fn, opts);
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    const st = a instanceof Ref ? ctx.rangeStats(a) : null;
    if (st) {
      const e = onStats(st);
      if (e) return e;
      continue;
    }
    const e = forEachNumber(args.length === 1 ? args : [a], ctx, fn, opts);
    if (e) return e;
  }
  return null;
}
