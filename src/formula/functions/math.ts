/**
 * Math & trig functions, SUMIF(S), SUMPRODUCT and SUBTOTAL. Criteria matching and range scanning live in logical.ts.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, num, toNumber, type Matrix, type Value } from '../values';
import { getFunction, registerFunctions, type EagerFunctionDef, type FnContext } from './registry';
import { forEachNumber } from './helpers';
import { compileCriteria, criteriaPairs, fix15, oddIndexes, resizedGrid, scanCriteria, toGrid, type Grid } from './logical';

// ---- numeric helpers ---------------------------------------------------------------------------------------------

type RoundMode = 'half' | 'up' | 'down';

function roundDigits(n: number, digits: number, mode: RoundMode): number {
  const d = Math.trunc(digits);
  if (d > 308) return n;
  const f = Math.pow(10, Math.abs(d));
  const x = d >= 0 ? n * f : n / f;
  if (!Number.isFinite(x)) return n;
  const ax = Math.abs(fix15(x));
  const r = mode === 'half' ? Math.floor(ax + 0.5) : mode === 'up' ? Math.ceil(ax) : Math.floor(ax);
  const signed = n < 0 ? -r : r;
  return d >= 0 ? signed / f : signed * f;
}

/** Arguments of a lifted function as numbers; returns the first coercion error. Missing args become `defaults`. */
function nums(args: Value[], defaults: number[] = []): number[] | FormulaError {
  const out: number[] = [];
  const len = Math.max(args.length, defaults.length);
  for (let i = 0; i < len; i++) {
    if (i >= args.length || (args[i] === null && defaults[i] !== undefined)) {
      out.push(defaults[i]);
      continue;
    }
    const n = toNumber(args[i] as Scalar);
    if (n instanceof FormulaError) return n;
    out.push(n);
  }
  return out;
}

/** Lifted function of fixed numeric args (optional trailing args get defaults). */
function numFn(
  minArgs: number,
  maxArgs: number,
  f: (...xs: number[]) => number | FormulaError,
  defaults: number[] = [],
): EagerFunctionDef {
  return {
    minArgs,
    maxArgs,
    lift: true,
    fn: (args) => {
      const xs = nums(args, defaults);
      if (xs instanceof FormulaError) return xs;
      const r = f(...xs);
      return r instanceof FormulaError ? r : num(r);
    },
  };
}

const unary = (f: (x: number) => number | FormulaError): EagerFunctionDef => numFn(1, 1, f);

const FACTS: number[] = [1];
for (let i = 1; i <= 170; i++) FACTS[i] = FACTS[i - 1] * i;

function fact(n: number): number | FormulaError {
  const k = Math.trunc(n);
  return k < 0 || k > 170 ? ERR.NUM : FACTS[k];
}

function combin(n: number, k: number): number | FormulaError {
  n = Math.trunc(n);
  k = Math.trunc(k);
  if (n < 0 || k < 0 || n < k) return ERR.NUM;
  k = Math.min(k, n - k);
  let r = 1;
  for (let i = 1; i <= k; i++) r = (r * (n - k + i)) / i;
  return Math.round(r);
}

function gcd2(a: number, b: number): number {
  while (b) [a, b] = [b, a % b];
  return a;
}

function integerArgs(args: Value[], ctx: FnContext): number[] | FormulaError {
  const out: number[] = [];
  let bad = false;
  const e = forEachNumber(args, ctx, (n) => {
    if (n < 0 || n >= 2 ** 53) bad = true;
    out.push(Math.trunc(n));
  });
  if (e) return e;
  return bad ? ERR.NUM : out;
}

/** Signed multiple rounding shared by CEILING/FLOOR variants: `dir` 1 = up (toward +inf), -1 = down. */
function toMultiple(n: number, sig: number, dir: 1 | -1): number {
  const q = fix15(n / sig);
  const r = dir === 1 ? Math.ceil(q) : Math.floor(q);
  return fix15(r * sig);
}

function ceilingXl(n: number, sig: number): number | FormulaError {
  if (n === 0 || sig === 0) return 0;
  if (n > 0 && sig < 0) return ERR.NUM;
  if (n < 0 && sig < 0) return -toMultiple(-n, -sig, 1); // away from zero
  return toMultiple(n, sig, 1);
}

function floorXl(n: number, sig: number): number | FormulaError {
  if (sig === 0) return n === 0 ? 0 : ERR.DIV0;
  if (n === 0) return 0;
  if (n > 0 && sig < 0) return ERR.NUM;
  if (n < 0 && sig < 0) return -toMultiple(-n, -sig, -1); // toward zero
  return toMultiple(n, sig, -1);
}

function ceilingMath(n: number, sig: number, mode: number): number {
  sig = Math.abs(sig);
  if (sig === 0 || n === 0) return 0;
  if (n < 0 && mode !== 0) return -toMultiple(-n, sig, 1);
  return toMultiple(n, sig, 1);
}

function floorMath(n: number, sig: number, mode: number): number {
  sig = Math.abs(sig);
  if (sig === 0 || n === 0) return 0;
  if (n < 0 && mode !== 0) return -toMultiple(-n, sig, -1);
  return toMultiple(n, sig, -1);
}

function evenOdd(n: number, odd: boolean): number {
  const sign = n < 0 ? -1 : 1;
  let a = Math.ceil(fix15(Math.abs(n)));
  if (odd) {
    if (a % 2 === 0) a += 1;
  } else if (a % 2 === 1) a += 1;
  return sign * a;
}

/** Pairwise sums of SUMX2MY2-style functions: both arrays the same size, only number pairs count. */
function pairSum(args: Value[], ctx: FnContext, f: (x: number, y: number) => number): Value {
  const a = ctx.matrix(args[0]);
  const b = ctx.matrix(args[1]);
  if (a.length * a[0].length !== b.length * b[0].length) return ERR.NA;
  const bc = b[0].length;
  const ac = a[0].length;
  let s = 0;
  for (let i = 0; i < a.length * ac; i++) {
    const x = a[Math.floor(i / ac)][i % ac];
    const y = b[Math.floor(i / bc)][i % bc];
    if (x instanceof FormulaError) return x;
    if (y instanceof FormulaError) return y;
    if (typeof x === 'number' && typeof y === 'number') s += f(x, y);
  }
  return num(s);
}

// ---- SUMPRODUCT / SUMIF(S) / SUBTOTAL ---------------------------------------------------------------------------

function sumProduct(args: Value[], ctx: FnContext): Value {
  const grids: Grid[] = [];
  for (const a of args) {
    const g = toGrid(a, ctx);
    if (g instanceof FormulaError) return g;
    if (grids.length && (g.rows !== grids[0].rows || g.cols !== grids[0].cols)) return ERR.VALUE;
    grids.push(g);
  }
  // Every position outside the smallest scanned area has a blank factor, so its product is 0.
  let sr = Infinity;
  let sc = Infinity;
  for (const g of grids) {
    sr = Math.min(sr, g.scanRows);
    sc = Math.min(sc, g.scanCols);
  }
  let total = 0;
  let error: FormulaError | null = null;
  for (let r = 0; r < sr; r++)
    for (let c = 0; c < sc; c++) {
      let p = 1;
      for (let i = 0; i < grids.length; i++) {
        const v = grids[i].get(r, c);
        if (typeof v === 'number') p *= v;
        else {
          if (v instanceof FormulaError) error ??= v;
          p = 0;
        }
      }
      total += p;
    }
  // Errors anywhere (even outside the common scanned area) make SUMPRODUCT fail.
  if (!error)
    for (const g of grids)
      if (g.scanRows > sr || g.scanCols > sc)
        for (let r = 0; r < g.scanRows && !error; r++)
          for (let c = 0; c < g.scanCols; c++) {
            if (r < sr && c < sc) continue;
            const v = g.get(r, c);
            if (v instanceof FormulaError) {
              error = v;
              break;
            }
          }
  return error ?? num(total);
}

function sumIfs(sumArg: Value, pairsFrom: number, args: Value[], ctx: FnContext): Value {
  const sum = toGrid(sumArg, ctx);
  if (sum instanceof FormulaError) return sum;
  const p = criteriaPairs(args, pairsFrom, ctx, sum);
  if (p instanceof FormulaError) return p;
  let s = 0;
  let error: FormulaError | null = null;
  scanCriteria(p.ranges, p.matchers, [sum], (r, c) => {
    const v = sum.get(r, c);
    if (typeof v === 'number') s += v;
    else if (v instanceof FormulaError) {
      error = v;
      return false;
    }
    return true;
  });
  return error ?? num(s);
}

function sumIf(args: Value[], ctx: FnContext): Value {
  const range = toGrid(args[0], ctx);
  if (range instanceof FormulaError) return range;
  const m = compileCriteria(args[1] as Scalar);
  const hasSum = args.length > 2 && !ctx.isMissing(2);
  const sum = hasSum ? resizedGrid(args[2], range.rows, range.cols, ctx) : range;
  if (sum instanceof FormulaError) return sum;
  let s = 0;
  let error: FormulaError | null = null;
  scanCriteria([range], [m], [sum], (r, c) => {
    const v = sum.get(r, c);
    if (typeof v === 'number') s += v;
    else if (v instanceof FormulaError) {
      error = v;
      return false;
    }
    return true;
  });
  return error ?? num(s);
}

const SUBTOTAL_FNS = ['AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'PRODUCT', 'STDEV', 'STDEVP', 'SUM', 'VAR', 'VARP'];
const NESTED_SUBTOTAL = /\b(SUBTOTAL|AGGREGATE)\s*\(/i;

/** SUBTOTAL: like the underlying aggregate, but cells that hold SUBTOTAL/AGGREGATE formulas are skipped. */
function subtotal(args: Value[], ctx: FnContext): Value {
  const code = toNumber(ctx.scalar(args[0]));
  if (code instanceof FormulaError) return code;
  const k = Math.trunc(code);
  const idx = k >= 101 && k <= 111 ? k - 101 : k >= 1 && k <= 11 ? k - 1 : -1;
  if (idx < 0) return ERR.VALUE;
  const def = getFunction(SUBTOTAL_FNS[idx]);
  if (!def || def.lazy) return ERR.NAME;
  const rest: Value[] = [];
  for (let i = 1; i < args.length; i++) {
    const a = args[i];
    if (!(a instanceof Ref)) {
      if (a instanceof FormulaError) return a;
      rest.push(a);
      continue;
    }
    const used = ctx.host.getUsedRange(a.sheet);
    const r2 = Math.min(a.r2, used.rows - 1);
    const c2 = Math.min(a.c2, used.cols - 1);
    if (r2 < a.r1 || c2 < a.c1) continue;
    const m: Matrix = [];
    for (let r = a.r1; r <= r2; r++) {
      const row: Scalar[] = [];
      for (let c = a.c1; c <= c2; c++) {
        const f = ctx.host.getFormula({ sheet: a.sheet, row: r, col: c });
        row.push(f !== null && NESTED_SUBTOTAL.test(f) ? null : ctx.cell(a.sheet, r, c));
      }
      m.push(row);
    }
    rest.push(m);
  }
  if (rest.length === 0) rest.push([[null]]);
  return def.fn(rest, ctx);
}

// ---- registration ------------------------------------------------------------------------------------------------

const DEG = Math.PI / 180;

registerFunctions({
  ABS: unary(Math.abs),
  SIGN: unary(Math.sign),
  INT: unary(Math.floor),
  SQRT: unary((x) => (x < 0 ? ERR.NUM : Math.sqrt(x))),
  SQRTPI: unary((x) => (x < 0 ? ERR.NUM : Math.sqrt(x * Math.PI))),
  EXP: unary(Math.exp),
  LN: unary((x) => (x <= 0 ? ERR.NUM : Math.log(x))),
  LOG10: unary((x) => (x <= 0 ? ERR.NUM : Math.log10(x))),
  LOG: numFn(
    1,
    2,
    (x, b) => {
      if (x <= 0 || b <= 0) return ERR.NUM;
      if (b === 1) return ERR.DIV0;
      return b === 10 ? Math.log10(x) : Math.log(x) / Math.log(b);
    },
    [NaN, 10],
  ),
  POWER: numFn(2, 2, (a, b) => {
    if (a === 0 && b === 0) return ERR.NUM;
    if (a === 0 && b < 0) return ERR.DIV0;
    return Math.pow(a, b);
  }),
  PI: { minArgs: 0, fn: () => Math.PI },
  MOD: numFn(2, 2, (n, d) => {
    if (d === 0) return ERR.DIV0;
    const r = n - d * Math.floor(n / d);
    return fix15(r) === fix15(d) ? 0 : r;
  }),
  QUOTIENT: numFn(2, 2, (n, d) => (d === 0 ? ERR.DIV0 : Math.trunc(n / d))),
  ROUND: numFn(2, 2, (n, d) => roundDigits(n, d, 'half')),
  ROUNDUP: numFn(2, 2, (n, d) => roundDigits(n, d, 'up')),
  ROUNDDOWN: numFn(2, 2, (n, d) => roundDigits(n, d, 'down')),
  TRUNC: numFn(1, 2, (n, d) => roundDigits(n, d, 'down'), [NaN, 0]),
  MROUND: numFn(2, 2, (n, m) => {
    if (m === 0 || n === 0) return 0;
    if (n * m < 0) return ERR.NUM;
    return fix15(roundDigits(n / m, 0, 'half') * m);
  }),
  CEILING: numFn(2, 2, ceilingXl),
  FLOOR: numFn(2, 2, floorXl),
  'CEILING.MATH': numFn(1, 3, ceilingMath, [NaN, 1, 0]),
  'FLOOR.MATH': numFn(1, 3, floorMath, [NaN, 1, 0]),
  'CEILING.PRECISE': numFn(1, 2, (n, s) => ceilingMath(n, s, 0), [NaN, 1]),
  'ISO.CEILING': numFn(1, 2, (n, s) => ceilingMath(n, s, 0), [NaN, 1]),
  'FLOOR.PRECISE': numFn(1, 2, (n, s) => floorMath(n, s, 0), [NaN, 1]),
  EVEN: unary((x) => evenOdd(x, false)),
  ODD: unary((x) => evenOdd(x, true)),
  FACT: unary(fact),
  FACTDOUBLE: unary((x) => {
    const k = Math.trunc(x);
    if (k < -1) return ERR.NUM;
    let r = 1;
    for (let i = k; i > 1; i -= 2) r *= i;
    return r;
  }),
  COMBIN: numFn(2, 2, combin),
  COMBINA: numFn(2, 2, (n, k) => (Math.trunc(n) < 0 || Math.trunc(k) < 0 ? ERR.NUM : combin(n + k - 1, k))),
  PERMUT: numFn(2, 2, (n, k) => {
    n = Math.trunc(n);
    k = Math.trunc(k);
    if (n < 0 || k < 0 || n < k) return ERR.NUM;
    let r = 1;
    for (let i = n - k + 1; i <= n; i++) r *= i;
    return r;
  }),
  DEGREES: unary((x) => x / DEG),
  RADIANS: unary((x) => x * DEG),
  SIN: unary(Math.sin),
  COS: unary(Math.cos),
  TAN: unary(Math.tan),
  ASIN: unary((x) => (x < -1 || x > 1 ? ERR.NUM : Math.asin(x))),
  ACOS: unary((x) => (x < -1 || x > 1 ? ERR.NUM : Math.acos(x))),
  ATAN: unary(Math.atan),
  ATAN2: numFn(2, 2, (x, y) => (x === 0 && y === 0 ? ERR.DIV0 : Math.atan2(y, x))),
  SINH: unary(Math.sinh),
  COSH: unary(Math.cosh),
  TANH: unary(Math.tanh),
  ASINH: unary(Math.asinh),
  ACOSH: unary((x) => (x < 1 ? ERR.NUM : Math.acosh(x))),
  ATANH: unary((x) => (x <= -1 || x >= 1 ? ERR.NUM : Math.atanh(x))),
  COT: unary((x) => (x === 0 ? ERR.DIV0 : 1 / Math.tan(x))),
  CSC: unary((x) => (x === 0 ? ERR.DIV0 : 1 / Math.sin(x))),
  SEC: unary((x) => 1 / Math.cos(x)),
  COTH: unary((x) => (x === 0 ? ERR.DIV0 : 1 / Math.tanh(x))),
  CSCH: unary((x) => (x === 0 ? ERR.DIV0 : 1 / Math.sinh(x))),
  SECH: unary((x) => 1 / Math.cosh(x)),
  ACOT: unary((x) => Math.PI / 2 - Math.atan(x)),
  ACOTH: unary((x) => (Math.abs(x) <= 1 ? ERR.NUM : 0.5 * Math.log((x + 1) / (x - 1)))),
  RANDBETWEEN: {
    minArgs: 2,
    lift: true,
    volatile: true,
    fn: (args) => {
      const xs = nums(args);
      if (xs instanceof FormulaError) return xs;
      const lo = Math.ceil(xs[0]);
      const hi = Math.floor(xs[1]);
      if (lo > hi) return ERR.NUM;
      return lo + Math.floor(Math.random() * (hi - lo + 1));
    },
  },
  PRODUCT: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let p = 1;
      let n = 0;
      const e = forEachNumber(args, ctx, (x) => {
        p *= x;
        n++;
      });
      return e ?? (n === 0 ? 0 : num(p));
    },
  },
  SUMSQ: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let s = 0;
      const e = forEachNumber(args, ctx, (x) => (s += x * x));
      return e ?? num(s);
    },
  },
  GCD: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      const xs = integerArgs(args, ctx);
      return xs instanceof FormulaError ? xs : xs.reduce(gcd2, 0);
    },
  },
  LCM: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      const xs = integerArgs(args, ctx);
      if (xs instanceof FormulaError) return xs;
      let l = 1;
      for (const x of xs) {
        if (x === 0) return 0;
        l = (l / gcd2(l, x)) * x;
      }
      return num(l);
    },
  },
  MULTINOMIAL: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      const xs = integerArgs(args, ctx);
      if (xs instanceof FormulaError) return xs;
      let total = 0;
      let r = 1;
      for (const x of xs) {
        total += x;
        const c = combin(total, x);
        if (c instanceof FormulaError) return c;
        r *= c;
      }
      return num(r);
    },
  },
  SUMX2MY2: { minArgs: 2, arrayArgs: true, fn: (a, ctx) => pairSum(a, ctx, (x, y) => x * x - y * y) },
  SUMX2PY2: { minArgs: 2, arrayArgs: true, fn: (a, ctx) => pairSum(a, ctx, (x, y) => x * x + y * y) },
  SUMXMY2: { minArgs: 2, arrayArgs: true, fn: (a, ctx) => pairSum(a, ctx, (x, y) => (x - y) * (x - y)) },
  SUMPRODUCT: { minArgs: 1, maxArgs: 255, arrayArgs: true, fn: sumProduct },
  SUMIF: { minArgs: 2, maxArgs: 3, lift: [1], fn: sumIf },
  SUMIFS: { minArgs: 3, maxArgs: 255, lift: oddIndexes(2), fn: (args, ctx) => sumIfs(args[0], 1, args, ctx) },
  SUBTOTAL: { minArgs: 2, maxArgs: 255, fn: subtotal },
});
