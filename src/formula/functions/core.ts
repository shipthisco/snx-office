/**
 * Essential functions: SUM, AVERAGE, COUNT, MIN, MAX, IF, IFERROR, AND, OR, NOT, CONCATENATE,
 * plus the volatile set RAND, NOW, TODAY, OFFSET, INDIRECT.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, toBoolean, toNumber, toText, type Matrix, type Value } from '../values';
import { registerFunctions, type FnContext, type LazyArg } from './registry';
import { foldNumbers, forEachLogical, operandValue } from './helpers';

function lazyIf([cond, whenTrue, whenFalse]: LazyArg[], ctx: FnContext): Value {
  const c = operandValue(cond(), ctx);
  const pickBranch = (b: boolean): Value => (b ? (whenTrue ? whenTrue() : true) : whenFalse ? whenFalse() : false);
  if (!Array.isArray(c)) {
    const b = toBoolean(c);
    if (b instanceof FormulaError) return b;
    return pickBranch(b);
  }
  // Array condition: evaluate each branch at most once and pick element-wise.
  let t: Scalar | Matrix | undefined;
  let f: Scalar | Matrix | undefined;
  return c.map((row, r) =>
    row.map((x, k) => {
      const b = toBoolean(x);
      if (b instanceof FormulaError) return b;
      let v: Scalar | Matrix;
      if (b) v = t ??= whenTrue ? operandValue(whenTrue(), ctx) : true;
      else v = f ??= whenFalse ? operandValue(whenFalse(), ctx) : false;
      if (!Array.isArray(v)) return v;
      const rr = v.length === 1 ? 0 : r;
      const cc = v[0].length === 1 ? 0 : k;
      return rr < v.length && cc < v[0].length ? v[rr][cc] : ERR.NA;
    }),
  );
}

function lazyIfError([value, alt]: LazyArg[], ctx: FnContext): Value {
  const raw = value();
  if (raw instanceof Ref && !raw.isCell && !ctx.arrayMode) {
    // keep the reference when it is fine (IFERROR can feed a range to an outer function)
    return ctx.scalar(raw) instanceof FormulaError ? operandOrRef(alt(), ctx) : raw;
  }
  const v = operandValue(raw, ctx);
  if (v instanceof FormulaError) return operandOrRef(alt(), ctx);
  if (!Array.isArray(v)) return v;
  let a: Scalar | Matrix | undefined;
  return v.map((row) =>
    row.map((x) => {
      if (!(x instanceof FormulaError)) return x;
      a ??= operandValue(alt(), ctx);
      return Array.isArray(a) ? a[0][0] : a;
    }),
  );
}

function operandOrRef(v: Value, ctx: FnContext): Value {
  return v instanceof Ref ? v : operandValue(v, ctx);
}

registerFunctions({
  SUM: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let s = 0;
      const e = foldNumbers(args, ctx, (n) => (s += n), (st) => {
        if (st.error) return st.error;
        s += st.sum;
        return null;
      });
      return e ?? s;
    },
  },
  AVERAGE: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let s = 0;
      let n = 0;
      const e = foldNumbers(args, ctx, (x) => {
        s += x;
        n++;
      }, (st) => {
        if (st.error) return st.error;
        s += st.sum;
        n += st.count;
        return null;
      });
      if (e) return e;
      return n === 0 ? ERR.DIV0 : s / n;
    },
  },
  COUNT: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let n = 0;
      foldNumbers(args, ctx, () => n++, (st) => {
        n += st.count;
        return null;
      }, { ignoreErrors: true });
      return n;
    },
  },
  MIN: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let m = Infinity;
      const e = foldNumbers(args, ctx, (x) => {
        if (x < m) m = x;
      }, (st) => {
        if (st.error) return st.error;
        if (st.min < m) m = st.min;
        return null;
      });
      return e ?? (m === Infinity ? 0 : m);
    },
  },
  MAX: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let m = -Infinity;
      const e = foldNumbers(args, ctx, (x) => {
        if (x > m) m = x;
      }, (st) => {
        if (st.error) return st.error;
        if (st.max > m) m = st.max;
        return null;
      });
      return e ?? (m === -Infinity ? 0 : m);
    },
  },
  IF: { minArgs: 1, maxArgs: 3, lazy: true, fn: lazyIf },
  IFERROR: { minArgs: 2, maxArgs: 2, lazy: true, fn: lazyIfError },
  AND: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let all = true;
      const r = forEachLogical(args, ctx, (b) => (all &&= b));
      if (r instanceof FormulaError) return r;
      return r === 0 ? ERR.VALUE : all;
    },
  },
  OR: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let any = false;
      const r = forEachLogical(args, ctx, (b) => (any ||= b));
      if (r instanceof FormulaError) return r;
      return r === 0 ? ERR.VALUE : any;
    },
  },
  NOT: {
    minArgs: 1,
    lift: true,
    fn: ([x]) => {
      const b = toBoolean(x as Scalar);
      return b instanceof FormulaError ? b : !b;
    },
  },
  CONCATENATE: {
    minArgs: 1,
    maxArgs: 255,
    lift: true,
    fn: (args) => {
      let s = '';
      for (const a of args) {
        const t = toText(a as Scalar);
        if (t instanceof FormulaError) return t;
        s += t;
      }
      return s.length > 32767 ? ERR.VALUE : s;
    },
  },
  TRUE: { minArgs: 0, fn: () => true },
  FALSE: { minArgs: 0, fn: () => false },
  RAND: { minArgs: 0, volatile: true, fn: () => Math.random() },
  NOW: { minArgs: 0, volatile: true, fn: (_a, ctx) => ctx.now() },
  TODAY: { minArgs: 0, volatile: true, fn: (_a, ctx) => Math.floor(ctx.now()) },
  OFFSET: {
    minArgs: 3,
    maxArgs: 5,
    volatile: true,
    fn: (args, ctx) => {
      const base = args[0];
      if (base instanceof FormulaError) return base;
      if (!(base instanceof Ref)) return ERR.VALUE;
      const nums: number[] = [];
      for (let i = 1; i < 5; i++) {
        if (i >= args.length || ctx.isMissing(i)) {
          nums.push(i === 3 ? base.rows : i === 4 ? base.cols : 0);
          continue;
        }
        const n = toNumber(ctx.scalar(args[i]));
        if (n instanceof FormulaError) return n;
        nums.push(Math.trunc(n));
      }
      const [dr, dc, h, w] = nums;
      if (h === 0 || w === 0) return ERR.REF;
      const r1 = base.r1 + dr;
      const c1 = base.c1 + dc;
      const r2 = r1 + (h > 0 ? h - 1 : h + 1);
      const c2 = c1 + (w > 0 ? w - 1 : w + 1);
      return ctx.ref(base.sheet, Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2));
    },
  },
  INDIRECT: {
    minArgs: 1,
    maxArgs: 2,
    volatile: true,
    fn: (args, ctx) => {
      const t = ctx.scalar(args[0]);
      if (t instanceof FormulaError) return t;
      if (args.length > 1 && !ctx.isMissing(1)) {
        const a1 = toBoolean(ctx.scalar(args[1]));
        if (a1 instanceof FormulaError) return a1;
        if (!a1) return ERR.REF; // R1C1 style not supported yet
      }
      const text = toText(t);
      if (text instanceof FormulaError) return text;
      return ctx.refFromText(text);
    },
  },
});
