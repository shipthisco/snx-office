/**
 * Function registry for the formula engine.
 *
 * ADDING A FUNCTION
 * -----------------
 *   import { registerFunction } from './registry';
 *   import { ERR, toNumber, isError, num } from '../values';
 *
 *   registerFunction('SQRT', {
 *     minArgs: 1, maxArgs: 1,
 *     lift: true,                      // args are Scalars; arrays are mapped element-wise automatically
 *     fn: ([x]) => {
 *       const n = toNumber(x as Scalar);
 *       if (isError(n)) return n;
 *       return n < 0 ? ERR.NUM : Math.sqrt(n);
 *     },
 *   });
 *
 * Put new functions in src/formula/functions/<category>.ts and import that file from functions/index.ts
 * (registration happens at module load). Names are upper-case; `_xlfn.` prefixes are stripped before lookup,
 * so register 'STDEV.S', not '_xlfn.STDEV.S'.
 *
 * ARGUMENT MODES
 * --------------
 *  - default (eager): `fn(args: Value[], ctx)`. Each arg is a Scalar, a Matrix (Scalar[][]) or a Ref (a range
 *    reference; read it with ctx.forEach / ctx.matrix / ctx.scalar). Refs are NOT dereferenced for you, so
 *    reference-taking functions (ROW, OFFSET, INDEX, ISREF, CELL...) see the reference itself.
 *    A missing argument (e.g. IF(A1,,2)) arrives as null; use `ctx.isMissing(i)` to tell it from a blank cell.
 *  - lift: true | number[]: the listed args (or all) are reduced to Scalars first — single-cell refs are read,
 *    multi-cell refs use implicit intersection (or become arrays inside array formulas) — and if any of them is
 *    an array the function is applied element-wise (Excel broadcasting). Ideal for scalar functions (ABS, LEFT, ...).
 *  - lazy: true: `fn(args: LazyArg[], ctx)`; each arg is a thunk evaluated on demand (IF, IFERROR, CHOOSE,
 *    SWITCH, AND-style short circuits). A thunk may be called more than once; it re-evaluates each time.
 *  - arrayArgs: true: the arguments are evaluated in array context, i.e. `A1:A3*B1:B3` inside the call produces
 *    an array instead of using implicit intersection. Set this for aggregates and anything taking arrays
 *    (SUM, SUMPRODUCT, COUNT, AVERAGE, INDEX, MATCH, LOOKUPs, MMULT...). Array context is inherited by nested calls.
 *  - volatile: true: cells using the function recalc on every engine.setCell (RAND, NOW, TODAY, OFFSET, INDIRECT).
 *
 * Return a Scalar, a Matrix or a Ref. Use FormulaError values (ERR.VALUE, ERR.NA...) for errors; never throw.
 * Helpers for common patterns (numbers from args per Excel aggregate rules, criteria matching) live in
 * functions/helpers.ts.
 */
import type { FormulaHost, Scalar } from '../types';
import type { FormulaError } from '../types';
import type { Matrix, Ref, Value } from '../values';
import type { RangeStats } from '../aggcache';

export type LazyArg = () => Value;

/** Evaluation context handed to every function call. */
export interface FnContext {
  /** Sheet / position of the formula cell being evaluated (0-based). */
  readonly sheet: string;
  readonly row: number;
  readonly col: number;
  readonly host: FormulaHost;
  /** True when evaluating in array context (see arrayArgs). */
  readonly arrayMode: boolean;
  /** Value of one cell (canonical sheet name). Formula cells pending recalc are computed first. */
  cell(sheet: string, row: number, col: number): Scalar;
  /** Reduce any value to a Scalar: refs by implicit intersection with the formula cell, arrays by top-left. */
  scalar(v: Value): Scalar;
  /** Any value as a 2D array (refs read; whole-column/row refs clamped to the used range). */
  matrix(v: Value): Matrix;
  /**
   * Visit every value of a Ref/Matrix/Scalar in row-major order. Refs are clipped to the sheet's used range, so
   * cells outside it (always blank) are not visited. Return `false` from fn to stop early.
   */
  forEach(v: Value, fn: (value: Scalar, r: number, c: number) => void | boolean): void;
  /** Build a reference; sheet null = the formula's sheet. Returns #REF! when out of bounds or unknown sheet. */
  ref(sheet: string | null, r1: number, c1: number, r2: number, c2: number): Ref | FormulaError;
  /** Parse "A1", "Sheet2!B2:C4" or a defined name into a Ref (for INDIRECT). */
  refFromText(text: string): Ref | FormulaError;
  /** True when argument i of the current eager call was omitted (e.g. the 2nd of IF(A1,,2)). */
  isMissing(i: number): boolean;
  /** Current date-time as a serial number (local time). */
  now(): number;
  /** Calculation pass id when the engine provides one: caches keyed on it are valid for one pass. */
  readonly calcId?: number;
  /** Alias of calcId. */
  readonly epoch?: number;
  /**
   * Aggregates of a range reference, cached per calculation pass (shared by every formula using the same
   * range or the same top-left anchor). null: scan the range yourself.
   */
  rangeStats?(ref: Ref): RangeStats | null;
}

export type EagerFn = (args: Value[], ctx: FnContext) => Value;
export type LazyFn = (args: LazyArg[], ctx: FnContext) => Value;

interface BaseDef {
  minArgs: number;
  /** Default: minArgs. Use Infinity for variadic functions (Excel's limit is 255). */
  maxArgs?: number;
  volatile?: boolean;
  arrayArgs?: boolean;
}

export interface EagerFunctionDef extends BaseDef {
  lazy?: false;
  lift?: boolean | number[];
  fn: EagerFn;
}

export interface LazyFunctionDef extends BaseDef {
  lazy: true;
  fn: LazyFn;
}

export type FunctionDef = EagerFunctionDef | LazyFunctionDef;

/** Registered definition with resolved defaults. */
export type ResolvedFunctionDef = FunctionDef & { name: string; maxArgs: number; liftSet: Set<number> | 'all' | null };

const registry = new Map<string, ResolvedFunctionDef>();

/** Register (or replace) a function. Name is case-insensitive. */
export function registerFunction(name: string, def: FunctionDef): void {
  const up = name.toUpperCase();
  const lift = def.lazy ? undefined : def.lift;
  const liftSet = lift === true ? 'all' : Array.isArray(lift) ? new Set(lift) : null;
  registry.set(up, { ...def, name: up, maxArgs: def.maxArgs ?? def.minArgs, liftSet } as ResolvedFunctionDef);
}

/** Register several functions at once. */
export function registerFunctions(defs: Record<string, FunctionDef>): void {
  for (const [name, def] of Object.entries(defs)) registerFunction(name, def);
}

/** Look up a function by normalised (upper-case, no _xlfn.) name. */
export function getFunction(name: string): ResolvedFunctionDef | undefined {
  return registry.get(name);
}

export function hasFunction(name: string): boolean {
  return registry.has(name.toUpperCase());
}

/** Names of all registered functions, sorted (for autocomplete). */
export function listFunctions(): string[] {
  return [...registry.keys()].sort();
}

export function isVolatileFunction(name: string): boolean {
  return registry.get(name)?.volatile === true;
}
