/**
 * Financial: PMT, IPMT, PPMT, FV, PV, NPV, XNPV, IRR, XIRR, RATE, NPER, SLN, SYD, DB, DDB, EFFECT, NOMINAL,
 * CUMIPMT, CUMPRINC. Sign convention follows Excel (cash paid out is negative).
 * Root finders use Newton's method with a bisection fallback, so they converge where Excel does and fail with #NUM!.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, num, toNumber, type Value } from '../values';
import { registerFunctions, type EagerFunctionDef, type FnContext } from './registry';
import { forEachNumber } from './helpers';

// ---- time value of money -------------------------------------------------------------------------------------

export function fv(rate: number, nper: number, pmt: number, pv: number, type: number): number {
  if (rate === 0) return -(pv + pmt * nper);
  const g = Math.pow(1 + rate, nper);
  return -(pv * g + (pmt * (1 + rate * type) * (g - 1)) / rate);
}

export function pmt(rate: number, nper: number, pv: number, fvv: number, type: number): number {
  if (rate === 0) return -(pv + fvv) / nper;
  const g = Math.pow(1 + rate, nper);
  return -(rate * (fvv + pv * g)) / ((1 + rate * type) * (g - 1));
}

export function pv(rate: number, nper: number, pmtv: number, fvv: number, type: number): number {
  if (rate === 0) return -(fvv + pmtv * nper);
  const g = Math.pow(1 + rate, nper);
  return -(fvv + (pmtv * (1 + rate * type) * (g - 1)) / rate) / g;
}

export function ipmt(rate: number, per: number, nper: number, pvv: number, fvv: number, type: number): number {
  const p = pmt(rate, nper, pvv, fvv, type);
  let interest: number;
  if (per === 1) interest = type === 1 ? 0 : -pvv;
  else if (type === 1) interest = fv(rate, per - 2, p, pvv, 1) - p;
  else interest = fv(rate, per - 1, p, pvv, 0);
  return interest * rate;
}

function nper(rate: number, pmtv: number, pvv: number, fvv: number, type: number): number | FormulaError {
  if (rate === 0) return pmtv === 0 ? ERR.NUM : num(-(pvv + fvv) / pmtv);
  const a = pmtv * (1 + rate * type);
  const x = (a - fvv * rate) / (a + pvv * rate);
  if (x <= 0 || rate <= -1) return ERR.NUM;
  return num(Math.log(x) / Math.log(1 + rate));
}

/**
 * Root of f near guess: Newton (numeric derivative) then bisection over a bracket found by scanning.
 * lo bounds the domain (e.g. rate > -1).
 */
function solve(f: (x: number) => number, guess: number, lo: number): number | FormulaError {
  let x = guess;
  for (let i = 0; i < 100; i++) {
    const y = f(x);
    if (!Number.isFinite(y)) break;
    if (Math.abs(y) < 1e-10) return x;
    const h = Math.max(1e-7, Math.abs(x) * 1e-7);
    const d = (f(x + h) - f(x - h)) / (2 * h);
    if (!Number.isFinite(d) || d === 0) break;
    let nx = x - y / d;
    if (nx <= lo) nx = (x + lo) / 2;
    if (Math.abs(nx - x) < 1e-12 * Math.max(1, Math.abs(x))) return Math.abs(f(nx)) < 1e-6 ? nx : ERR.NUM;
    x = nx;
  }
  // bracket search outward from the guess
  const points = [lo + 1e-9];
  for (let v = -0.99; v < 10; v += 0.01) points.push(v);
  for (let v = 10; v <= 1e4; v *= 1.5) points.push(v);
  let pa = points[0];
  let fa = f(pa);
  for (let k = 1; k < points.length; k++) {
    const pb = points[k];
    if (pb <= lo) continue;
    const fb = f(pb);
    if (Number.isFinite(fa) && Number.isFinite(fb) && fa * fb <= 0) return bisect(f, pa, pb, fa);
    pa = pb;
    fa = fb;
  }
  return ERR.NUM;
}

function bisect(f: (x: number) => number, a: number, b: number, fa: number): number {
  for (let i = 0; i < 200; i++) {
    const m = (a + b) / 2;
    const fm = f(m);
    if (Math.abs(fm) < 1e-12 || b - a < 1e-15) return m;
    if (fa * fm < 0) b = m;
    else {
      a = m;
      fa = fm;
    }
  }
  return (a + b) / 2;
}

// ---- argument helpers ---------------------------------------------------------------------------------------

/** Numeric args (missing/blank optional args take defaults). Returns error or numbers. */
function nums(args: Value[], defaults: number[]): number[] | FormulaError {
  const out: number[] = [];
  for (let i = 0; i < defaults.length; i++) {
    const a = args[i];
    if (i >= args.length || a === null) {
      if (Number.isNaN(defaults[i])) return ERR.VALUE;
      out.push(defaults[i]);
      continue;
    }
    const n = toNumber(a as Scalar);
    if (n instanceof FormulaError) return n;
    out.push(n);
  }
  return out;
}

const REQ = NaN;

/** A lifted numeric function with `defaults` (NaN = required) and min arg count. */
function numeric(minArgs: number, defaults: number[], f: (x: number[]) => number | FormulaError): EagerFunctionDef {
  return {
    minArgs,
    maxArgs: defaults.length,
    lift: true,
    fn: (args) => {
      const x = nums(args, defaults);
      if (x instanceof FormulaError) return x;
      const r = f(x);
      return r instanceof FormulaError ? r : num(r);
    },
  };
}

const typeOf = (t: number): number => (t !== 0 ? 1 : 0);

/** Values for IRR/NPV-style cash flows from refs/arrays (numbers only) — errors propagate. */
function cashFlows(v: Value, ctx: FnContext): number[] | FormulaError {
  const out: number[] = [];
  const e = forEachNumber([v instanceof Ref || Array.isArray(v) ? v : [[v]]], ctx, (n) => out.push(n));
  return e ?? out;
}

/** Paired values/dates for XNPV/XIRR. */
function datedFlows(values: Value, dates: Value, ctx: FnContext): { v: number[]; d: number[] } | FormulaError {
  const vs = ctx.matrix(values).flat();
  const ds = ctx.matrix(dates).flat();
  if (vs.length !== ds.length) return ERR.NUM;
  const v: number[] = [];
  const d: number[] = [];
  for (let i = 0; i < vs.length; i++) {
    const a = vs[i];
    const b = ds[i];
    if (a instanceof FormulaError) return a;
    if (b instanceof FormulaError) return b;
    if (typeof a !== 'number' || (typeof b !== 'number' && typeof b !== 'string')) return ERR.VALUE;
    const dn = toNumber(b);
    if (dn instanceof FormulaError) return dn;
    if (dn < 0) return ERR.NUM;
    v.push(a);
    d.push(Math.floor(dn));
  }
  if (!v.length) return ERR.NUM;
  for (let i = 1; i < d.length; i++) if (d[i] < d[0]) return ERR.NUM;
  return { v, d };
}

function xnpv(rate: number, v: number[], d: number[]): number {
  let s = 0;
  for (let i = 0; i < v.length; i++) s += v[i] / Math.pow(1 + rate, (d[i] - d[0]) / 365);
  return s;
}

function hasSignChange(v: number[]): boolean {
  return v.some((x) => x > 0) && v.some((x) => x < 0);
}

function db(cost: number, salvage: number, life: number, period: number, month: number): number | FormulaError {
  if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || month < 1 || month > 12) return ERR.NUM;
  if (period > life + 1 || (month === 12 && period > life)) return ERR.NUM;
  if (cost === 0) return 0;
  const rate = Math.round((1 - Math.pow(salvage / cost, 1 / life)) * 1000) / 1000;
  let total = (cost * rate * month) / 12;
  if (Math.trunc(period) === 1) return total;
  let dep = 0;
  for (let p = 2; p <= Math.trunc(period); p++) {
    dep = p === life + 1 ? ((cost - total) * rate * (12 - month)) / 12 : (cost - total) * rate;
    total += dep;
  }
  return dep;
}

function ddb(cost: number, salvage: number, life: number, period: number, factor: number): number | FormulaError {
  if (cost < 0 || salvage < 0 || life <= 0 || period <= 0 || factor <= 0 || period > life) return ERR.NUM;
  let total = 0;
  let dep = 0;
  const last = Math.ceil(period);
  for (let p = 1; p <= last; p++) {
    dep = Math.max(0, Math.min((cost - total) * (factor / life), cost - salvage - total));
    total += dep;
  }
  return dep;
}

function cumulative(principal: boolean) {
  return (x: number[]): number | FormulaError => {
    const [rate, n, pvv, start, end, type] = x;
    const s = Math.ceil(start);
    const e = Math.floor(end);
    if (rate <= 0 || n <= 0 || pvv <= 0 || s < 1 || e < s || e > n || (type !== 0 && type !== 1)) return ERR.NUM;
    const p = pmt(rate, n, pvv, 0, type);
    let sum = 0;
    for (let k = s; k <= e; k++) {
      const i = ipmt(rate, k, n, pvv, 0, type);
      sum += principal ? p - i : i;
    }
    return sum;
  };
}

registerFunctions({
  PMT: numeric(3, [REQ, REQ, REQ, 0, 0], ([r, n, p, f, t]) => (n === 0 ? ERR.NUM : pmt(r, n, p, f, typeOf(t)))),
  FV: numeric(3, [REQ, REQ, REQ, 0, 0], ([r, n, p, v, t]) => fv(r, n, p, v, typeOf(t))),
  PV: numeric(3, [REQ, REQ, REQ, 0, 0], ([r, n, p, f, t]) => pv(r, n, p, f, typeOf(t))),
  NPER: numeric(3, [REQ, REQ, REQ, 0, 0], ([r, p, v, f, t]) => nper(r, p, v, f, typeOf(t))),
  IPMT: numeric(4, [REQ, REQ, REQ, REQ, 0, 0], ([r, per, n, v, f, t]) =>
    per < 1 || per > n ? ERR.NUM : ipmt(r, per, n, v, f, typeOf(t)),
  ),
  PPMT: numeric(4, [REQ, REQ, REQ, REQ, 0, 0], ([r, per, n, v, f, t]) =>
    per < 1 || per > n ? ERR.NUM : pmt(r, n, v, f, typeOf(t)) - ipmt(r, per, n, v, f, typeOf(t)),
  ),
  RATE: numeric(3, [REQ, REQ, REQ, 0, 0, 0.1], ([n, p, v, f, t, g]) => {
    if (n <= 0) return ERR.NUM;
    const ty = typeOf(t);
    return solve((r) => (Math.abs(r) < 1e-12 ? v + p * n + f : v * Math.pow(1 + r, n) + (p * (1 + r * ty) * (Math.pow(1 + r, n) - 1)) / r + f), g, -1);
  }),
  SLN: numeric(3, [REQ, REQ, REQ], ([c, s, l]) => (l === 0 ? ERR.DIV0 : (c - s) / l)),
  SYD: numeric(4, [REQ, REQ, REQ, REQ], ([c, s, l, p]) => (l <= 0 || p <= 0 || p > l || s < 0 ? ERR.NUM : ((c - s) * (l - p + 1) * 2) / (l * (l + 1)))),
  DB: numeric(4, [REQ, REQ, REQ, REQ, 12], ([c, s, l, p, m]) => db(c, s, l, p, Math.trunc(m))),
  DDB: numeric(4, [REQ, REQ, REQ, REQ, 2], ([c, s, l, p, f]) => ddb(c, s, l, p, f)),
  EFFECT: numeric(2, [REQ, REQ], ([r, n]) => {
    const k = Math.trunc(n);
    return r <= 0 || k < 1 ? ERR.NUM : Math.pow(1 + r / k, k) - 1;
  }),
  NOMINAL: numeric(2, [REQ, REQ], ([r, n]) => {
    const k = Math.trunc(n);
    return r <= 0 || k < 1 ? ERR.NUM : k * (Math.pow(1 + r, 1 / k) - 1);
  }),
  CUMIPMT: numeric(6, [REQ, REQ, REQ, REQ, REQ, REQ], cumulative(false)),
  CUMPRINC: numeric(6, [REQ, REQ, REQ, REQ, REQ, REQ], cumulative(true)),
  NPV: {
    minArgs: 2,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      const r = toNumber(ctx.scalar(args[0]));
      if (r instanceof FormulaError) return r;
      if (r === -1) return ERR.DIV0;
      let s = 0;
      let i = 0;
      const e = forEachNumber(args.slice(1), ctx, (v) => {
        i++;
        s += v / Math.pow(1 + r, i);
      });
      return e ?? num(s);
    },
  },
  XNPV: {
    minArgs: 3,
    arrayArgs: true,
    fn: (args, ctx) => {
      const r = toNumber(ctx.scalar(args[0]));
      if (r instanceof FormulaError) return r;
      if (r <= -1) return ERR.NUM;
      const fl = datedFlows(args[1], args[2], ctx);
      if (fl instanceof FormulaError) return fl;
      return num(xnpv(r, fl.v, fl.d));
    },
  },
  IRR: {
    minArgs: 1,
    maxArgs: 2,
    arrayArgs: true,
    fn: (args, ctx) => {
      const v = cashFlows(args[0], ctx);
      if (v instanceof FormulaError) return v;
      const g = args.length > 1 && !ctx.isMissing(1) ? toNumber(ctx.scalar(args[1])) : 0.1;
      if (g instanceof FormulaError) return g;
      if (!hasSignChange(v)) return ERR.NUM;
      const npv = (r: number): number => {
        let s = 0;
        let f = 1;
        for (let i = 0; i < v.length; i++) {
          s += v[i] / f;
          f *= 1 + r;
        }
        return s;
      };
      return solve(npv, g, -1);
    },
  },
  XIRR: {
    minArgs: 2,
    maxArgs: 3,
    arrayArgs: true,
    fn: (args, ctx) => {
      const fl = datedFlows(args[0], args[1], ctx);
      if (fl instanceof FormulaError) return fl;
      const g = args.length > 2 && !ctx.isMissing(2) ? toNumber(ctx.scalar(args[2])) : 0.1;
      if (g instanceof FormulaError) return g;
      if (!hasSignChange(fl.v)) return ERR.NUM;
      return solve((r) => xnpv(r, fl.v, fl.d), g, -1);
    },
  },
});
