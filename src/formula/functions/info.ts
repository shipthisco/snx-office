/**
 * Information functions: IS* predicates, NA, TYPE, N, ERROR.TYPE, ISREF, ISFORMULA, SHEET(S).
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, toNumber, type Value } from '../values';
import { registerFunctions, type EagerFunctionDef } from './registry';

/** Lifted one-argument predicate (arrays map element-wise; refs are read). */
const is = (f: (v: Scalar) => boolean): EagerFunctionDef => ({ minArgs: 1, lift: true, fn: ([v]) => f(v as Scalar) });

function parity(odd: boolean): EagerFunctionDef {
  return {
    minArgs: 1,
    lift: true,
    fn: ([v]) => {
      const x = v as Scalar;
      if (typeof x === 'boolean') return ERR.VALUE;
      const n = toNumber(x);
      if (n instanceof FormulaError) return n;
      const isOdd = Math.abs(Math.trunc(n)) % 2 === 1;
      return odd ? isOdd : !isOdd;
    },
  };
}

const ERROR_TYPE: Record<string, number> = {
  '#NULL!': 1,
  '#DIV/0!': 2,
  '#VALUE!': 3,
  '#REF!': 4,
  '#NAME?': 5,
  '#NUM!': 6,
  '#N/A': 7,
  '#SPILL!': 9,
  '#CALC!': 14,
};

function typeOf(v: Value): number {
  if (Array.isArray(v)) return 64;
  if (typeof v === 'number' || v === null) return 1;
  if (typeof v === 'string') return 2;
  if (typeof v === 'boolean') return 4;
  return 16;
}

registerFunctions({
  ISBLANK: is((v) => v === null),
  ISNUMBER: is((v) => typeof v === 'number'),
  ISTEXT: is((v) => typeof v === 'string'),
  ISNONTEXT: is((v) => typeof v !== 'string'),
  ISLOGICAL: is((v) => typeof v === 'boolean'),
  ISERROR: is((v) => v instanceof FormulaError),
  ISERR: is((v) => v instanceof FormulaError && v.code !== '#N/A'),
  ISNA: is((v) => v instanceof FormulaError && v.code === '#N/A'),
  ISEVEN: parity(false),
  ISODD: parity(true),
  NA: { minArgs: 0, fn: () => ERR.NA },
  'ERROR.TYPE': {
    minArgs: 1,
    lift: true,
    fn: ([v]) => (v instanceof FormulaError && ERROR_TYPE[v.code] !== undefined ? ERROR_TYPE[v.code] : ERR.NA),
  },
  N: {
    minArgs: 1,
    fn: ([v], ctx) => {
      const x = v instanceof Ref ? ctx.cell(v.sheet, v.r1, v.c1) : Array.isArray(v) ? v[0][0] : v;
      if (typeof x === 'number' || x instanceof FormulaError) return x;
      if (typeof x === 'boolean') return x ? 1 : 0;
      return 0;
    },
  },
  TYPE: {
    minArgs: 1,
    fn: ([v], ctx) => {
      if (v instanceof Ref) return v.isCell ? typeOf(ctx.cell(v.sheet, v.r1, v.c1)) : 64;
      return typeOf(v);
    },
  },
  ISREF: { minArgs: 1, fn: ([v]) => v instanceof Ref },
  ISFORMULA: {
    minArgs: 1,
    fn: ([v], ctx) => {
      if (!(v instanceof Ref)) return v instanceof FormulaError ? v : ERR.VALUE;
      return ctx.host.getFormula({ sheet: v.sheet, row: v.r1, col: v.c1 }) !== null;
    },
  },
  SHEET: {
    minArgs: 0,
    maxArgs: 1,
    fn: (args, ctx) => {
      const names = ctx.host.sheetNames();
      const find = (s: string): number => names.findIndex((n) => n.toLowerCase() === s.toLowerCase()) + 1;
      if (args.length === 0 || ctx.isMissing(0)) return find(ctx.sheet);
      const v = args[0];
      if (v instanceof Ref) return find(v.sheet);
      if (typeof v === 'string') return find(v) || ERR.NA;
      return v instanceof FormulaError ? v : ERR.VALUE;
    },
  },
  SHEETS: {
    minArgs: 0,
    maxArgs: 1,
    fn: (args, ctx) => {
      if (args.length === 0 || ctx.isMissing(0)) return ctx.host.sheetNames().length;
      const v = args[0];
      return v instanceof Ref ? 1 : v instanceof FormulaError ? v : ERR.VALUE;
    },
  },
});

