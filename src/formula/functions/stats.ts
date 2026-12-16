/**
 * Statistical functions: counting, conditional aggregates (COUNTIF(S), AVERAGEIF(S), MAXIFS, MINIFS),
 * order statistics, dispersion, regression and the normal distribution.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, num, toNumber, type Value } from '../values';
import { registerFunctions, type EagerFunctionDef, type FnContext } from './registry';
import { collectNumbers, forEachNumber, type NumberScanOptions } from './helpers';
import { compileCriteria, criteriaPairs, oddIndexes, resizedGrid, scanCriteria, toGrid, type Grid } from './logical';

// ---- counting ---------------------------------------------------------------------------------------------------

function countA(args: Value[], ctx: FnContext): Value {
  let n = 0;
  args.forEach((a, i) => {
    if (a instanceof Ref || Array.isArray(a)) {
      const st = a instanceof Ref && ctx.rangeStats ? ctx.rangeStats(a) : null;
      if (st) n += st.countA;
      else
        ctx.forEach(a, (x) => {
          if (x !== null) n++;
        });
    } else if (a !== null || ctx.isMissing(i)) n++;
  });
  return n;
}

function countBlank(args: Value[], ctx: FnContext): Value {
  const g = toGrid(args[0], ctx);
  if (g instanceof FormulaError) return g;
  let n = g.rows * g.cols - g.scanRows * g.scanCols;
  for (let r = 0; r < g.scanRows; r++)
    for (let c = 0; c < g.scanCols; c++) {
      const v = g.get(r, c);
      if (v === null || v === '') n++;
    }
  return n;
}

// ---- conditional aggregates -----------------------------------------------------------------------------------

/** Shared body of AVERAGEIF(S)/MAXIFS/MINIFS: visit numeric cells of `target` where all criteria match. */
function scanTarget(
  target: Grid,
  ranges: Grid[],
  matchers: ReturnType<typeof compileCriteria>[],
  fn: (n: number) => void,
): FormulaError | null {
  let error: FormulaError | null = null;
  scanCriteria(ranges, matchers, [target], (r, c) => {
    const v = target.get(r, c);
    if (typeof v === 'number') fn(v);
    else if (v instanceof FormulaError) {
      error = v;
      return false;
    }
    return true;
  });
  return error;
}

function countIf(args: Value[], ctx: FnContext): Value {
  const g = toGrid(args[0], ctx);
  if (g instanceof FormulaError) return g;
  let n = 0;
  const tail = scanCriteria([g], [compileCriteria(args[1] as Scalar)], [], () => {
    n++;
  });
  return n + tail;
}

function countIfs(args: Value[], ctx: FnContext): Value {
  const p = criteriaPairs(args, 0, ctx);
  if (p instanceof FormulaError) return p;
  let n = 0;
  const tail = scanCriteria(p.ranges, p.matchers, [], () => {
    n++;
  });
  return n + tail;
}

function averageIf(args: Value[], ctx: FnContext): Value {
  const range = toGrid(args[0], ctx);
  if (range instanceof FormulaError) return range;
  const hasAvg = args.length > 2 && !ctx.isMissing(2);
  const target = hasAvg ? resizedGrid(args[2], range.rows, range.cols, ctx) : range;
  if (target instanceof FormulaError) return target;
  let s = 0;
  let n = 0;
  const e = scanTarget(target, [range], [compileCriteria(args[1] as Scalar)], (x) => {
    s += x;
    n++;
  });
  return e ?? (n === 0 ? ERR.DIV0 : s / n);
}

type IfsReducer = (target: Grid, p: { ranges: Grid[]; matchers: ReturnType<typeof compileCriteria>[] }) => Value;

function ifsFn(reduce: IfsReducer): EagerFunctionDef {
  return {
    minArgs: 3,
    maxArgs: 255,
    lift: oddIndexes(2),
    fn: (args, ctx) => {
      const target = toGrid(args[0], ctx);
      if (target instanceof FormulaError) return target;
      const p = criteriaPairs(args, 1, ctx, target);
      if (p instanceof FormulaError) return p;
      return reduce(target, p);
    },
  };
}

const averageIfs = ifsFn((target, p) => {
  let s = 0;
  let n = 0;
  const e = scanTarget(target, p.ranges, p.matchers, (x) => {
    s += x;
    n++;
  });
  return e ?? (n === 0 ? ERR.DIV0 : s / n);
});

const extremeIfs = (sign: 1 | -1): EagerFunctionDef =>
  ifsFn((target, p) => {
    let m = -Infinity;
    const e = scanTarget(target, p.ranges, p.matchers, (x) => {
      if (x * sign > m) m = x * sign;
    });
    return e ?? (m === -Infinity ? 0 : m * sign);
  });

// ---- order statistics -------------------------------------------------------------------------------------------

function sortedNumbers(v: Value[], ctx: FnContext, opts?: NumberScanOptions): Float64Array | FormulaError {
  const xs = collectNumbers(v, ctx, opts);
  if (xs instanceof FormulaError) return xs;
  return Float64Array.from(xs).sort();
}

function median(args: Value[], ctx: FnContext): Value {
  const s = sortedNumbers(args, ctx);
  if (s instanceof FormulaError) return s;
  const n = s.length;
  if (n === 0) return ERR.NUM;
  return n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2;
}

/** Most frequent numbers in order of first appearance, with their count. */
function modes(args: Value[], ctx: FnContext): number[] | FormulaError {
  const xs = collectNumbers(args, ctx);
  if (xs instanceof FormulaError) return xs;
  const counts = new Map<number, number>();
  let best = 1;
  for (const x of xs) {
    const c = (counts.get(x) ?? 0) + 1;
    counts.set(x, c);
    if (c > best) best = c;
  }
  if (best < 2) return ERR.NA;
  const out: number[] = [];
  for (const [x, c] of counts) if (c === best) out.push(x);
  return out;
}

function kth(args: Value[], ctx: FnContext, largest: boolean): Value {
  const s = sortedNumbers([args[0]], ctx);
  if (s instanceof FormulaError) return s;
  const kv = toNumber(args[1] as Scalar);
  if (kv instanceof FormulaError) return kv;
  const k = Math.ceil(kv);
  if (k < 1 || k > s.length) return ERR.NUM;
  return largest ? s[s.length - k] : s[k - 1];
}

function rank(args: Value[], ctx: FnContext, avg: boolean): Value {
  const x = toNumber(args[0] as Scalar);
  if (x instanceof FormulaError) return x;
  let asc = false;
  if (args.length > 2 && !ctx.isMissing(2)) {
    const o = toNumber(ctx.scalar(args[2]));
    if (o instanceof FormulaError) return o;
    asc = o !== 0;
  }
  let before = 0;
  let equal = 0;
  const e = forEachNumber([args[1]], ctx, (n) => {
    if (n === x) equal++;
    else if (asc ? n < x : n > x) before++;
  });
  if (e) return e;
  if (equal === 0) return ERR.NA;
  return avg ? before + (equal + 1) / 2 : before + 1;
}

function percentile(s: Float64Array, k: number, exclusive: boolean): number | FormulaError {
  const n = s.length;
  if (n === 0) return ERR.NUM;
  let h: number;
  if (exclusive) {
    if (k <= 0 || k >= 1) return ERR.NUM;
    h = (n + 1) * k - 1;
    if (h < 0 || h > n - 1) return ERR.NUM;
  } else {
    if (k < 0 || k > 1) return ERR.NUM;
    h = (n - 1) * k;
  }
  const lo = Math.floor(h);
  const frac = h - lo;
  return lo + 1 < n ? s[lo] + frac * (s[lo + 1] - s[lo]) : s[lo];
}

function percentileFn(exclusive: boolean, quartile: boolean): EagerFunctionDef {
  return {
    minArgs: 2,
    arrayArgs: true,
    lift: [1],
    fn: (args, ctx) => {
      const s = sortedNumbers([args[0]], ctx);
      if (s instanceof FormulaError) return s;
      let k = toNumber(args[1] as Scalar);
      if (k instanceof FormulaError) return k;
      if (quartile) {
        const q = Math.trunc(k);
        if (exclusive ? q < 1 || q > 3 : q < 0 || q > 4) return ERR.NUM;
        k = q / 4;
      }
      return percentile(s, k, exclusive);
    },
  };
}

function percentRank(exclusive: boolean): EagerFunctionDef {
  return {
    minArgs: 2,
    maxArgs: 3,
    arrayArgs: true,
    lift: [1, 2],
    fn: (args, ctx) => {
      const s = sortedNumbers([args[0]], ctx);
      if (s instanceof FormulaError) return s;
      const x = toNumber(args[1] as Scalar);
      if (x instanceof FormulaError) return x;
      let digits = 3;
      if (args.length > 2 && args[2] !== null) {
        const d = toNumber(args[2] as Scalar);
        if (d instanceof FormulaError) return d;
        digits = Math.trunc(d);
        if (digits < 1) return ERR.NUM;
      }
      const n = s.length;
      if (n === 0 || x < s[0] || x > s[n - 1]) return ERR.NA;
      let i = 0;
      while (i < n && s[i] < x) i++;
      let pos: number; // fractional count of values below x
      if (s[i] === x) pos = i;
      else pos = i - 1 + (x - s[i - 1]) / (s[i] - s[i - 1]);
      const r = exclusive ? (pos + 1) / (n + 1) : n === 1 ? 1 : pos / (n - 1);
      const f = Math.pow(10, digits);
      return Math.floor(Number((r * f).toPrecision(15))) / f;
    },
  };
}

// ---- dispersion -------------------------------------------------------------------------------------------------

function moments(xs: number[]): { n: number; mean: number; ss: number } {
  const n = xs.length;
  let s = 0;
  for (const x of xs) s += x;
  const mean = n ? s / n : 0;
  let ss = 0;
  for (const x of xs) ss += (x - mean) * (x - mean);
  return { n, mean, ss };
}

function variance(sample: boolean, sqrt: boolean, aMode: boolean): EagerFunctionDef {
  return {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      const xs = collectNumbers(args, ctx, { aMode });
      if (xs instanceof FormulaError) return xs;
      const { n, ss } = moments(xs);
      const d = sample ? n - 1 : n;
      if (d <= 0) return ERR.DIV0;
      return sqrt ? Math.sqrt(ss / d) : ss / d;
    },
  };
}

function aggregate(f: (xs: number[]) => number | FormulaError, opts?: NumberScanOptions): EagerFunctionDef {
  return {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      const xs = collectNumbers(args, ctx, opts);
      if (xs instanceof FormulaError) return xs;
      const r = f(xs);
      return r instanceof FormulaError ? r : num(r);
    },
  };
}

function skew(xs: number[]): number | FormulaError {
  const { n, mean, ss } = moments(xs);
  if (n < 3 || ss === 0) return ERR.DIV0;
  const sd = Math.sqrt(ss / (n - 1));
  let s3 = 0;
  for (const x of xs) s3 += ((x - mean) / sd) ** 3;
  return (n / ((n - 1) * (n - 2))) * s3;
}

function kurt(xs: number[]): number | FormulaError {
  const { n, mean, ss } = moments(xs);
  if (n < 4 || ss === 0) return ERR.DIV0;
  const sd = Math.sqrt(ss / (n - 1));
  let s4 = 0;
  for (const x of xs) s4 += ((x - mean) / sd) ** 4;
  return ((n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3))) * s4 - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
}

// ---- paired data (regression) -------------------------------------------------------------------------------------

/** Number pairs from two same-sized arrays (pairs with a non-number on either side are skipped). */
function pairs(a: Value, b: Value, ctx: FnContext): { x: number[]; y: number[] } | FormulaError {
  const ga = ctx.matrix(a);
  const gb = ctx.matrix(b);
  const ac = ga[0].length;
  const bc = gb[0].length;
  const len = ga.length * ac;
  if (len !== gb.length * bc) return ERR.NA;
  const x: number[] = [];
  const y: number[] = [];
  for (let i = 0; i < len; i++) {
    const u = ga[Math.floor(i / ac)][i % ac];
    const v = gb[Math.floor(i / bc)][i % bc];
    if (u instanceof FormulaError) return u;
    if (v instanceof FormulaError) return v;
    if (typeof u === 'number' && typeof v === 'number') {
      x.push(u);
      y.push(v);
    }
  }
  return { x, y };
}

interface PairStats {
  n: number;
  mx: number;
  my: number;
  sxx: number;
  syy: number;
  sxy: number;
}

function pairStats(x: number[], y: number[]): PairStats {
  const a = moments(x);
  const b = moments(y);
  let sxy = 0;
  for (let i = 0; i < x.length; i++) sxy += (x[i] - a.mean) * (y[i] - b.mean);
  return { n: x.length, mx: a.mean, my: b.mean, sxx: a.ss, syy: b.ss, sxy };
}

/** Paired function: args[ya, xa] order is given by `yFirst` (SLOPE(known_y, known_x) vs CORREL(a, b)). */
function paired(f: (s: PairStats) => number | FormulaError, yFirst: boolean): EagerFunctionDef {
  return {
    minArgs: 2,
    arrayArgs: true,
    fn: (args, ctx) => {
      const p = yFirst ? pairs(args[1], args[0], ctx) : pairs(args[0], args[1], ctx);
      if (p instanceof FormulaError) return p;
      const r = f(pairStats(p.x, p.y));
      return r instanceof FormulaError ? r : num(r);
    },
  };
}

const correl = (s: PairStats): number | FormulaError =>
  s.n < 2 || s.sxx === 0 || s.syy === 0 ? ERR.DIV0 : s.sxy / Math.sqrt(s.sxx * s.syy);
const slope = (s: PairStats): number | FormulaError => (s.n < 2 || s.sxx === 0 ? ERR.DIV0 : s.sxy / s.sxx);

function forecast(args: Value[], ctx: FnContext): Value {
  const x = toNumber(ctx.scalar(args[0]));
  if (x instanceof FormulaError) return x;
  const p = pairs(args[2], args[1], ctx);
  if (p instanceof FormulaError) return p;
  const s = pairStats(p.x, p.y);
  const b = slope(s);
  if (b instanceof FormulaError) return b;
  return num(s.my - b * s.mx + b * x);
}

// ---- normal distribution ------------------------------------------------------------------------------------------

/** erf: Maclaurin series for |x| < 2.5, continued fraction for erfc beyond (about 1e-14 accuracy). */
function erf(x: number): number {
  const ax = Math.abs(x);
  if (ax < 2.5) {
    // Maclaurin series: converges fast enough here.
    let sum = ax;
    let term = ax;
    const x2 = ax * ax;
    for (let k = 1; k < 200; k++) {
      term *= -x2 / k;
      const t = term / (2 * k + 1);
      sum += t;
      if (Math.abs(t) < 1e-17 * Math.abs(sum)) break;
    }
    const r = (2 / Math.sqrt(Math.PI)) * sum;
    return x < 0 ? -r : r;
  }
  // Continued fraction for erfc at larger |x|.
  let f = 0;
  for (let k = 60; k >= 1; k--) f = k / 2 / (ax + f);
  const erfc = Math.exp(-ax * ax) / Math.sqrt(Math.PI) / (ax + f);
  return x < 0 ? erfc - 1 : 1 - erfc;
}

const normCdf = (z: number): number => 0.5 * (1 + erf(z / Math.SQRT2));
const normPdf = (z: number): number => Math.exp(-0.5 * z * z) / Math.sqrt(2 * Math.PI);

/** Inverse standard normal CDF: Hastings' rational approximation refined by Newton steps on normCdf. */
function normInv(p: number): number {
  const t = Math.sqrt(-2 * Math.log(Math.min(p, 1 - p)));
  const g = t - (2.515517 + 0.802853 * t + 0.010328 * t * t) / (1 + 1.432788 * t + 0.189269 * t * t + 0.001308 * t * t * t);
  let z = p < 0.5 ? -g : g;
  for (let i = 0; i < 50; i++) {
    const pdf = normPdf(z);
    if (pdf === 0) break;
    const d = (normCdf(z) - p) / pdf;
    z -= d;
    if (Math.abs(d) < 1e-14 * Math.max(1, Math.abs(z))) break;
  }
  return z;
}

function numArgs(args: Value[], count: number): number[] | FormulaError {
  const out: number[] = [];
  for (let i = 0; i < count; i++) {
    const n = toNumber((args[i] ?? null) as Scalar);
    if (n instanceof FormulaError) return n;
    out.push(n);
  }
  return out;
}

function liftedNums(minArgs: number, maxArgs: number, f: (xs: number[], argc: number) => number | FormulaError): EagerFunctionDef {
  return {
    minArgs,
    maxArgs,
    lift: true,
    fn: (args) => {
      const xs = numArgs(args, maxArgs);
      if (xs instanceof FormulaError) return xs;
      const r = f(xs, args.length);
      return r instanceof FormulaError ? r : num(r);
    },
  };
}

const normDist = ([x, mean, sd, cum]: number[]): number | FormulaError => {
  if (sd <= 0) return ERR.NUM;
  const z = (x - mean) / sd;
  return cum ? normCdf(z) : normPdf(z) / sd;
};
const normInvFn = ([p, mean, sd]: number[]): number | FormulaError =>
  p <= 0 || p >= 1 || sd <= 0 ? ERR.NUM : mean + sd * normInv(p);

// ---- registration -----------------------------------------------------------------------------------------------

const many = (fn: EagerFunctionDef['fn']): EagerFunctionDef => ({ minArgs: 1, maxArgs: 255, arrayArgs: true, fn });

registerFunctions({
  COUNTA: many(countA),
  COUNTBLANK: { minArgs: 1, fn: countBlank },
  COUNTIF: { minArgs: 2, lift: [1], fn: countIf },
  COUNTIFS: { minArgs: 2, maxArgs: 254, lift: oddIndexes(1), fn: countIfs },
  AVERAGEIF: { minArgs: 2, maxArgs: 3, lift: [1], fn: averageIf },
  AVERAGEIFS: averageIfs,
  MAXIFS: extremeIfs(1),
  MINIFS: extremeIfs(-1),
  AVERAGEA: aggregate((xs) => (xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : ERR.DIV0), { aMode: true }),
  MAXA: aggregate((xs) => (xs.length ? xs.reduce((a, b) => (b > a ? b : a), -Infinity) : 0), { aMode: true }),
  MINA: aggregate((xs) => (xs.length ? xs.reduce((a, b) => (b < a ? b : a), Infinity) : 0), { aMode: true }),
  MEDIAN: many(median),
  MODE: many((a, ctx) => {
    const m = modes(a, ctx);
    return m instanceof FormulaError ? m : m[0];
  }),
  'MODE.SNGL': many((a, ctx) => {
    const m = modes(a, ctx);
    return m instanceof FormulaError ? m : m[0];
  }),
  'MODE.MULT': many((a, ctx) => {
    const m = modes(a, ctx);
    return m instanceof FormulaError ? m : m.map((x) => [x]);
  }),
  LARGE: { minArgs: 2, arrayArgs: true, lift: [1], fn: (a, ctx) => kth(a, ctx, true) },
  SMALL: { minArgs: 2, arrayArgs: true, lift: [1], fn: (a, ctx) => kth(a, ctx, false) },
  RANK: { minArgs: 2, maxArgs: 3, lift: [0], fn: (a, ctx) => rank(a, ctx, false) },
  'RANK.EQ': { minArgs: 2, maxArgs: 3, lift: [0], fn: (a, ctx) => rank(a, ctx, false) },
  'RANK.AVG': { minArgs: 2, maxArgs: 3, lift: [0], fn: (a, ctx) => rank(a, ctx, true) },
  PERCENTILE: percentileFn(false, false),
  'PERCENTILE.INC': percentileFn(false, false),
  'PERCENTILE.EXC': percentileFn(true, false),
  QUARTILE: percentileFn(false, true),
  'QUARTILE.INC': percentileFn(false, true),
  'QUARTILE.EXC': percentileFn(true, true),
  PERCENTRANK: percentRank(false),
  'PERCENTRANK.INC': percentRank(false),
  'PERCENTRANK.EXC': percentRank(true),
  STDEV: variance(true, true, false),
  'STDEV.S': variance(true, true, false),
  STDEVP: variance(false, true, false),
  'STDEV.P': variance(false, true, false),
  STDEVA: variance(true, true, true),
  STDEVPA: variance(false, true, true),
  VAR: variance(true, false, false),
  'VAR.S': variance(true, false, false),
  VARP: variance(false, false, false),
  'VAR.P': variance(false, false, false),
  VARA: variance(true, false, true),
  VARPA: variance(false, false, true),
  DEVSQ: aggregate((xs) => moments(xs).ss),
  AVEDEV: aggregate((xs) => {
    if (!xs.length) return ERR.NUM;
    const { mean } = moments(xs);
    return xs.reduce((s, x) => s + Math.abs(x - mean), 0) / xs.length;
  }),
  GEOMEAN: aggregate((xs) => {
    if (!xs.length || xs.some((x) => x <= 0)) return ERR.NUM;
    return Math.exp(xs.reduce((s, x) => s + Math.log(x), 0) / xs.length);
  }),
  HARMEAN: aggregate((xs) => {
    if (!xs.length || xs.some((x) => x <= 0)) return ERR.NUM;
    return xs.length / xs.reduce((s, x) => s + 1 / x, 0);
  }),
  SKEW: aggregate(skew),
  KURT: aggregate(kurt),
  CORREL: paired(correl, false),
  PEARSON: paired(correl, false),
  RSQ: paired((s) => {
    const r = correl(s);
    return r instanceof FormulaError ? r : r * r;
  }, true),
  COVAR: paired((s) => (s.n === 0 ? ERR.DIV0 : s.sxy / s.n), false),
  'COVARIANCE.P': paired((s) => (s.n === 0 ? ERR.DIV0 : s.sxy / s.n), false),
  'COVARIANCE.S': paired((s) => (s.n < 2 ? ERR.DIV0 : s.sxy / (s.n - 1)), false),
  SLOPE: paired(slope, true),
  INTERCEPT: paired((s) => {
    const b = slope(s);
    return b instanceof FormulaError ? b : s.my - b * s.mx;
  }, true),
  FORECAST: { minArgs: 3, arrayArgs: true, fn: forecast },
  'FORECAST.LINEAR': { minArgs: 3, arrayArgs: true, fn: forecast },
  STANDARDIZE: liftedNums(3, 3, ([x, m, sd]) => (sd <= 0 ? ERR.NUM : (x - m) / sd)),
  'NORM.DIST': liftedNums(4, 4, normDist),
  NORMDIST: liftedNums(4, 4, normDist),
  'NORM.S.DIST': liftedNums(2, 2, ([z, cum]) => (cum ? normCdf(z) : normPdf(z))),
  NORMSDIST: liftedNums(1, 1, ([z]) => normCdf(z)),
  'NORM.INV': liftedNums(3, 3, normInvFn),
  NORMINV: liftedNums(3, 3, normInvFn),
  'NORM.S.INV': liftedNums(1, 1, ([p]) => (p <= 0 || p >= 1 ? ERR.NUM : normInv(p))),
  NORMSINV: liftedNums(1, 1, ([p]) => (p <= 0 || p >= 1 ? ERR.NUM : normInv(p))),
});
