/**
 * Lookup & reference: VLOOKUP, HLOOKUP, LOOKUP, XLOOKUP, MATCH, XMATCH, INDEX, CHOOSE, ROW(S), COLUMN(S),
 * ADDRESS, TRANSPOSE, UNIQUE, SORT, SORTBY, FILTER. (OFFSET and INDIRECT live in core.ts.)
 *
 * Performance: ranges are never copied into matrices for searching; vectors read cells on demand, whole-column
 * refs are clipped to the used range, approximate/binary modes are O(log n) and exact scans stop at the first hit.
 * When the engine exposes `calcId` on the context (a number that changes on every engine entry point, i.e. per
 * calculation pass), exact forward matches over ranges of 64+ cells are answered from a hash index built once
 * per pass and shared by every formula looking into the same range. Without calcId the functions scan.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, compareScalars, toBoolean, toNumber, type Matrix, type Value } from '../values';
import { registerFunctions, type FnContext, type FunctionDef, type LazyArg } from './registry';
import { operandValue } from './helpers';
import { colToLetters, MAX_COLS, MAX_ROWS, quoteSheet } from '../refs';
import { hasWildcard, wildcardRegExp } from './text';

// ---- vectors ------------------------------------------------------------------------------------------------

/** A 1-D view over a ref row/column or an array row/column. */
export interface Vec {
  readonly length: number;
  get(i: number): Scalar;
  /** Identity for the per-pass index cache (refs only). */
  readonly key: string | null;
}

/** 2-D view (refs clipped to the used range for searching). */
export interface Grid {
  readonly rows: number;
  readonly cols: number;
  get(r: number, c: number): Scalar;
  readonly ref: Ref | null;
}

export function gridOf(v: Value, ctx: FnContext, clip = true): Grid {
  if (v instanceof Ref) {
    let rows = v.rows;
    let cols = v.cols;
    if (clip) {
      const used = ctx.host.getUsedRange(v.sheet);
      rows = Math.max(0, Math.min(rows, used.rows - v.r1));
      cols = Math.max(0, Math.min(cols, used.cols - v.c1));
    }
    return { rows, cols, ref: v, get: (r, c) => ctx.cell(v.sheet, v.r1 + r, v.c1 + c) };
  }
  if (Array.isArray(v)) return { rows: v.length, cols: v[0].length, ref: null, get: (r, c) => v[r][c] };
  return { rows: 1, cols: 1, ref: null, get: () => v };
}

function colVec(g: Grid, c: number): Vec {
  const ref = g.ref;
  return { length: g.rows, get: (i) => g.get(i, c), key: ref ? `${ref.sheet}|C|${ref.r1}|${ref.c1 + c}|${g.rows}` : null };
}

function rowVec(g: Grid, r: number): Vec {
  const ref = g.ref;
  return { length: g.cols, get: (i) => g.get(r, i), key: ref ? `${ref.sheet}|R|${ref.r1 + r}|${ref.c1}|${g.cols}` : null };
}

/** A 1-D lookup array (one row or one column), or null when it is 2-D. */
function vectorOf(v: Value, ctx: FnContext): { vec: Vec; vertical: boolean } | null {
  const full = gridOf(v, ctx, false);
  if (full.cols === 1) return { vec: colVec(gridOf(v, ctx), 0), vertical: true };
  if (full.rows === 1) return { vec: rowVec(gridOf(v, ctx), 0), vertical: false };
  return null;
}

// ---- matching ---------------------------------------------------------------------------------------------

/** Lookup value prepared for fast comparisons. */
interface Needle {
  kind: 0 | 1 | 2; // number, text, boolean (same order as Excel's type ranking)
  n: number;
  s: string; // lower-case text
  b: boolean;
  re: RegExp | null;
}

function needleOf(x: Scalar, wildcards: boolean): Needle | FormulaError {
  if (x instanceof FormulaError) return x;
  if (x === null) x = 0;
  if (typeof x === 'number') return { kind: 0, n: x, s: '', b: false, re: null };
  if (typeof x === 'boolean') return { kind: 2, n: 0, s: '', b: x, re: null };
  const re = wildcards && hasWildcard(x) ? wildcardRegExp(x, true) : null;
  return { kind: 1, n: 0, s: x.toLowerCase(), b: false, re };
}

function numEq(a: number, b: number): boolean {
  return a === b || Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b)) * 1e-15;
}

function matches(cell: Scalar, nd: Needle): boolean {
  switch (nd.kind) {
    case 0:
      return typeof cell === 'number' && numEq(cell, nd.n);
    case 1:
      if (typeof cell !== 'string') return false;
      if (nd.re) return nd.re.test(cell);
      return cell.length === nd.s.length && (cell === nd.s || cell.toLowerCase() === nd.s);
    default:
      return cell === nd.b;
  }
}

/** cell vs needle by Excel ordering (numbers < text < booleans); null for blanks/errors (skipped). */
function cmp(cell: Scalar, nd: Needle): number | null {
  if (cell === null || cell instanceof FormulaError) return null;
  const k = typeof cell === 'number' ? 0 : typeof cell === 'string' ? 1 : 2;
  if (k !== nd.kind) return k < nd.kind ? -1 : 1;
  if (k === 0) return numEq(cell as number, nd.n) ? 0 : (cell as number) < nd.n ? -1 : 1;
  if (k === 1) {
    const t = (cell as string).toLowerCase();
    return t === nd.s ? 0 : t < nd.s ? -1 : 1;
  }
  return cell === nd.b ? 0 : cell ? 1 : -1;
}

function sameKind(cell: Scalar, nd: Needle): boolean {
  return nd.kind === 0 ? typeof cell === 'number' : nd.kind === 1 ? typeof cell === 'string' : typeof cell === 'boolean';
}

/**
 * Binary search. asc: last index whose value <= needle; desc: last index whose value >= needle.
 * Blank/error cells are skipped. Returns -1 when none.
 */
function bsearch(vec: Vec, nd: Needle, desc: boolean): number {
  let lo = 0;
  let hi = vec.length - 1;
  let ans = -1;
  while (lo <= hi) {
    const mid = (lo + hi) >>> 1;
    let m = mid;
    let c = cmp(vec.get(m), nd);
    while (c === null && m > lo) c = cmp(vec.get(--m), nd);
    if (c === null) {
      lo = mid + 1;
      continue;
    }
    if (desc ? c >= 0 : c <= 0) {
      ans = m;
      lo = mid + 1;
    } else hi = m - 1;
  }
  return ans;
}

// Per-calculation-pass hash index for exact lookups (enabled when the engine exposes ctx.calcId).
const INDEX_MIN = 64;
let indexPass: unknown = undefined;
const indexes = new Map<string, Map<string | number | boolean, number>>();

/** Numbers are keyed at 15 significant digits, matching Excel's equality. */
function numKey(n: number): number {
  return Number.isInteger(n) && Math.abs(n) < 1e15 ? n : Number(n.toPrecision(15));
}

function indexKey(cell: Scalar): string | number | boolean | null {
  if (typeof cell === 'number') return numKey(cell);
  if (typeof cell === 'string') return 's' + cell.toLowerCase();
  if (typeof cell === 'boolean') return cell;
  return null;
}

function cachedFind(vec: Vec, nd: Needle, ctx: FnContext): number | undefined {
  const calcId = (ctx as unknown as { calcId?: unknown }).calcId;
  if (calcId === undefined || vec.key === null || vec.length < INDEX_MIN || nd.re) return undefined;
  if (calcId !== indexPass) {
    indexes.clear();
    indexPass = calcId;
  }
  let idx = indexes.get(vec.key);
  if (!idx) {
    idx = new Map();
    for (let i = 0; i < vec.length; i++) {
      const k = indexKey(vec.get(i));
      if (k !== null && !idx.has(k)) idx.set(k, i);
    }
    indexes.set(vec.key, idx);
  }
  const hit = idx.get(nd.kind === 0 ? numKey(nd.n) : nd.kind === 1 ? 's' + nd.s : nd.b);
  return hit ?? -1;
}

/** First exact match scanning forward (or backward when reverse). */
function findExact(vec: Vec, nd: Needle, reverse: boolean, ctx: FnContext): number {
  if (!reverse) {
    const c = cachedFind(vec, nd, ctx);
    if (c !== undefined) return c;
    for (let i = 0; i < vec.length; i++) if (matches(vec.get(i), nd)) return i;
  } else for (let i = vec.length - 1; i >= 0; i--) if (matches(vec.get(i), nd)) return i;
  return -1;
}

/** XLOOKUP/XMATCH search. matchMode 0 exact, -1 exact-or-smaller, 1 exact-or-larger, 2 wildcard. */
function xsearch(vec: Vec, nd: Needle, matchMode: number, searchMode: number, ctx: FnContext): number {
  if (searchMode === 2 || searchMode === -2) {
    const desc = searchMode === -2;
    const i = bsearch(vec, nd, desc);
    const hitEq = i >= 0 && cmp(vec.get(i), nd) === 0;
    if (matchMode === 0 || matchMode === 2) return hitEq ? i : -1;
    if (hitEq) return i;
    // asc: i is the largest smaller value; desc: i is the smallest larger value
    let j = (matchMode === -1) === !desc ? i : i + 1;
    if (j < 0 || j >= vec.length) return -1;
    while (j < vec.length && j >= 0 && !sameKind(vec.get(j), nd)) j += desc === (matchMode === -1) ? 1 : -1;
    return j >= 0 && j < vec.length ? j : -1;
  }
  const reverse = searchMode === -1;
  if (matchMode === 0 || matchMode === 2) return findExact(vec, nd, reverse, ctx);
  let best = -1;
  let bestNd: Needle | null = null;
  const n = vec.length;
  for (let k = 0; k < n; k++) {
    const i = reverse ? n - 1 - k : k;
    const cell = vec.get(i);
    if (!sameKind(cell, nd)) continue;
    const c = cmp(cell, nd) as number;
    if (c === 0) return i;
    if (matchMode === -1 ? c > 0 : c < 0) continue;
    const d = bestNd ? (cmp(cell, bestNd) as number) : 0;
    if (!bestNd || (matchMode === -1 ? d > 0 : d < 0)) {
      best = i;
      bestNd = needleOf(cell, false) as Needle;
    }
  }
  return best;
}

// ---- argument helpers ---------------------------------------------------------------------------------------

function numArg(v: Value, ctx: FnContext): number | FormulaError {
  return toNumber(ctx.scalar(v));
}

function optInt(args: Value[], i: number, ctx: FnContext, dflt: number): number | FormulaError {
  if (i >= args.length || ctx.isMissing(i)) return dflt;
  const n = numArg(args[i], ctx);
  return n instanceof FormulaError ? n : Math.trunc(n);
}

function optBool(args: Value[], i: number, ctx: FnContext, dflt: boolean): boolean | FormulaError {
  if (i >= args.length || ctx.isMissing(i)) return dflt;
  return toBoolean(ctx.scalar(args[i]));
}

/** Slice (row i of a vertical lookup / column i of a horizontal one) of a return array. */
function sliceOf(v: Value, i: number, vertical: boolean, ctx: FnContext): Value {
  if (v instanceof Ref) {
    return vertical ? (ctx.ref(v.sheet, v.r1 + i, v.c1, v.r1 + i, v.c2) as Ref) : (ctx.ref(v.sheet, v.r1, v.c1 + i, v.r2, v.c1 + i) as Ref);
  }
  const m = ctx.matrix(v);
  if (vertical) return m[i] ? [m[i]] : ERR.REF;
  return m.map((row) => [row[i]]);
}

function lookupTable(horizontal: boolean) {
  return (args: Value[], ctx: FnContext): Value => {
    const g = gridOf(args[1], ctx);
    const full = gridOf(args[1], ctx, false);
    const idx = numArg(args[2], ctx);
    if (idx instanceof FormulaError) return idx;
    const k = Math.trunc(idx);
    if (k < 1) return ERR.VALUE;
    if (k > (horizontal ? full.rows : full.cols)) return ERR.REF;
    const approx = optBool(args, 3, ctx, true);
    if (approx instanceof FormulaError) return approx;
    const nd = needleOf(ctx.scalar(args[0]), !approx);
    if (nd instanceof FormulaError) return nd;
    const vec = horizontal ? rowVec(g, 0) : colVec(g, 0);
    let i: number;
    if (approx) {
      i = bsearch(vec, nd, false);
      if (i >= 0 && !sameKind(vec.get(i), nd)) i = -1;
    } else i = findExact(vec, nd, false, ctx);
    if (i < 0) return ERR.NA;
    return horizontal ? full.get(k - 1, i) : full.get(i, k - 1);
  };
}

function matchFn(args: Value[], ctx: FnContext): Value {
  const v = vectorOf(args[1], ctx);
  if (!v) return ERR.NA;
  const type = optInt(args, 2, ctx, 1);
  if (type instanceof FormulaError) return type;
  const nd = needleOf(ctx.scalar(args[0]), type === 0);
  if (nd instanceof FormulaError) return nd;
  let i: number;
  if (type === 0) i = findExact(v.vec, nd, false, ctx);
  else {
    i = bsearch(v.vec, nd, type < 0);
    if (i >= 0 && !sameKind(v.vec.get(i), nd)) i = -1;
  }
  return i < 0 ? ERR.NA : i + 1;
}

function xmatchFn(args: Value[], ctx: FnContext): Value {
  const v = vectorOf(args[1], ctx);
  if (!v) return ERR.VALUE;
  const mm = optInt(args, 2, ctx, 0);
  if (mm instanceof FormulaError) return mm;
  const sm = optInt(args, 3, ctx, 1);
  if (sm instanceof FormulaError) return sm;
  if (![0, -1, 1, 2].includes(mm) || ![1, -1, 2, -2].includes(sm)) return ERR.VALUE;
  const nd = needleOf(ctx.scalar(args[0]), mm === 2);
  if (nd instanceof FormulaError) return nd;
  const i = xsearch(v.vec, nd, mm, sm, ctx);
  return i < 0 ? ERR.NA : i + 1;
}

function xlookupFn(args: Value[], ctx: FnContext): Value {
  const v = vectorOf(args[1], ctx);
  if (!v) return ERR.VALUE;
  const ret = gridOf(args[2], ctx, false);
  const lookFull = gridOf(args[1], ctx, false);
  if (v.vertical ? ret.rows !== lookFull.rows : ret.cols !== lookFull.cols) return ERR.VALUE;
  const mm = optInt(args, 4, ctx, 0);
  if (mm instanceof FormulaError) return mm;
  const sm = optInt(args, 5, ctx, 1);
  if (sm instanceof FormulaError) return sm;
  if (![0, -1, 1, 2].includes(mm) || ![1, -1, 2, -2].includes(sm)) return ERR.VALUE;
  const nd = needleOf(ctx.scalar(args[0]), mm === 2);
  if (nd instanceof FormulaError) return nd;
  const i = xsearch(v.vec, nd, mm, sm, ctx);
  if (i < 0) return args.length > 3 && !ctx.isMissing(3) ? args[3] : ERR.NA;
  return sliceOf(args[2], i, v.vertical, ctx);
}

function lookupFn(args: Value[], ctx: FnContext): Value {
  const full = gridOf(args[1], ctx, false);
  const g = gridOf(args[1], ctx);
  const nd = needleOf(ctx.scalar(args[0]), false);
  if (nd instanceof FormulaError) return nd;
  let vec: Vec;
  let pick: (i: number) => Scalar;
  if (args.length > 2) {
    const v = vectorOf(args[1], ctx);
    const r = vectorOf(args[2], ctx);
    if (!v || !r) return ERR.NA;
    const rfull = gridOf(args[2], ctx, false);
    vec = v.vec;
    pick = (i) => (rfull.cols === 1 ? rfull.get(i, 0) : rfull.get(0, i));
  } else if (full.cols > full.rows) {
    vec = rowVec(g, 0);
    pick = (i) => full.get(full.rows - 1, i);
  } else {
    vec = colVec(g, 0);
    pick = (i) => full.get(i, full.cols - 1);
  }
  let i = bsearch(vec, nd, false);
  if (i >= 0 && !sameKind(vec.get(i), nd)) i = -1;
  return i < 0 ? ERR.NA : pick(i);
}

function indexFn(args: Value[], ctx: FnContext): Value {
  const a = args[0];
  if (a instanceof FormulaError) return a;
  const area = optInt(args, 3, ctx, 1);
  if (area instanceof FormulaError) return area;
  if (area !== 1) return ERR.REF;
  const g = gridOf(a, ctx, false);
  let r = optInt(args, 1, ctx, 0);
  if (r instanceof FormulaError) return r;
  let c = optInt(args, 2, ctx, 0);
  if (c instanceof FormulaError) return c;
  if (args.length < 3 && g.rows === 1 && g.cols > 1) {
    c = r;
    r = 1;
  } else if (args.length < 3 && g.cols === 1) c = 1;
  if (r < 0 || c < 0) return ERR.VALUE;
  if (r > g.rows || c > g.cols) return ERR.REF;
  if (a instanceof Ref) {
    const r1 = r === 0 ? a.r1 : a.r1 + r - 1;
    const r2 = r === 0 ? a.r2 : r1;
    const c1 = c === 0 ? a.c1 : a.c1 + c - 1;
    const c2 = c === 0 ? a.c2 : c1;
    return ctx.ref(a.sheet, r1, c1, r2, c2);
  }
  const m = ctx.matrix(a);
  if (r > 0 && c > 0) return m[r - 1][c - 1];
  if (r > 0) return [m[r - 1]];
  if (c > 0) return m.map((row) => [row[c - 1]]);
  return m;
}

function chooseFn(args: LazyArg[], ctx: FnContext): Value {
  const idx = operandValue(args[0](), ctx);
  const pick = (x: Scalar): number | FormulaError => {
    const n = toNumber(x);
    if (n instanceof FormulaError) return n;
    const k = Math.trunc(n);
    return k < 1 || k >= args.length ? ERR.VALUE : k;
  };
  if (!Array.isArray(idx)) {
    const k = pick(idx);
    return k instanceof FormulaError ? k : args[k]();
  }
  const cache = new Map<number, Scalar | Matrix>();
  return idx.map((row, r) =>
    row.map((x, c) => {
      const k = pick(x);
      if (k instanceof FormulaError) return k;
      let v = cache.get(k);
      if (v === undefined) {
        v = operandValue(args[k](), ctx);
        cache.set(k, v);
      }
      if (!Array.isArray(v)) return v;
      const rr = v.length === 1 ? 0 : r;
      const cc = v[0].length === 1 ? 0 : c;
      return rr < v.length && cc < v[0].length ? v[rr][cc] : ERR.NA;
    }),
  );
}

function rowColFn(isRow: boolean) {
  return (args: Value[], ctx: FnContext): Value => {
    if (args.length === 0 || ctx.isMissing(0)) return (isRow ? ctx.row : ctx.col) + 1;
    const a = args[0];
    if (a instanceof FormulaError) return a;
    if (!(a instanceof Ref)) return ERR.VALUE;
    const n = isRow ? a.rows : a.cols;
    const first = (isRow ? a.r1 : a.c1) + 1;
    if (n === 1 || !ctx.arrayMode) return first;
    const out: Matrix = [];
    if (isRow) for (let i = 0; i < n; i++) out.push([first + i]);
    else out.push(Array.from({ length: n }, (_, i) => first + i));
    return out;
  };
}

function addressFn(args: Value[], ctx: FnContext): Value {
  const r = toNumber(args[0] as Scalar);
  if (r instanceof FormulaError) return r;
  const c = toNumber(args[1] as Scalar);
  if (c instanceof FormulaError) return c;
  const row = Math.trunc(r);
  const col = Math.trunc(c);
  const abs = args.length > 2 && args[2] !== null ? toNumber(args[2] as Scalar) : 1;
  if (abs instanceof FormulaError) return abs;
  const a1 = args.length > 3 && !ctx.isMissing(3) ? toBoolean(args[3] as Scalar) : true;
  if (a1 instanceof FormulaError) return a1;
  if (row < 1 || col < 1 || row > MAX_ROWS || col > MAX_COLS || abs < 1 || abs > 4) return ERR.VALUE;
  const absRow = abs === 1 || abs === 2;
  const absCol = abs === 1 || abs === 3;
  let s: string;
  if (a1) s = (absCol ? '$' : '') + colToLetters(col - 1) + (absRow ? '$' : '') + row;
  else s = 'R' + (absRow ? row : `[${row}]`) + 'C' + (absCol ? col : `[${col}]`);
  if (args.length > 4 && args[4] !== null) {
    const sh = args[4] as Scalar;
    if (sh instanceof FormulaError) return sh;
    const name = String(typeof sh === 'boolean' ? (sh ? 'TRUE' : 'FALSE') : sh);
    if (name !== '') s = quoteSheet(name) + '!' + s;
  }
  return s;
}

// ---- dynamic-array functions (results are arrays; the engine shows the top-left value) ------------------------

function transpose(m: Matrix): Matrix {
  const out: Matrix = [];
  for (let c = 0; c < m[0].length; c++) out.push(m.map((row) => row[c]));
  return out;
}

function sortRank(v: Scalar): number {
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return 1;
  if (typeof v === 'boolean') return 2;
  return v === null ? 4 : 3;
}

/** Ascending comparison for SORT: numbers < text < booleans < errors < blanks. */
function sortCompare(a: Scalar, b: Scalar): number {
  const ra = sortRank(a);
  const rb = sortRank(b);
  if (ra !== rb || ra >= 3) return ra - rb;
  return compareScalars(a, b) as number;
}

function keyOf(row: Scalar[]): string {
  let k = '';
  for (const v of row) {
    if (typeof v === 'number') k += 'n' + v;
    else if (typeof v === 'string') k += 's' + v.toLowerCase();
    else if (typeof v === 'boolean') k += 'b' + v;
    else if (v === null) k += 'e';
    else k += 'x' + v.code;
    k += '\u0000';
  }
  return k;
}

function sortBy(m: Matrix, keys: { col: Scalar[]; order: number }[]): Matrix {
  const idx = m.map((_, i) => i);
  idx.sort((a, b) => {
    for (const k of keys) {
      const c = sortCompare(k.col[a], k.col[b]);
      if (c !== 0) return c * k.order;
    }
    return 0;
  });
  return idx.map((i) => m[i]);
}

function arrayFunctions(): Record<string, FunctionDef> {
  return {
    TRANSPOSE: {
      minArgs: 1,
      arrayArgs: true,
      fn: ([a], ctx) => (a instanceof FormulaError ? a : transpose(ctx.matrix(a))),
    },
    UNIQUE: {
      minArgs: 1,
      maxArgs: 3,
      arrayArgs: true,
      fn: (args, ctx) => {
        if (args[0] instanceof FormulaError) return args[0];
        const byCol = optBool(args, 1, ctx, false);
        if (byCol instanceof FormulaError) return byCol;
        const once = optBool(args, 2, ctx, false);
        if (once instanceof FormulaError) return once;
        let m = ctx.matrix(args[0]);
        if (byCol) m = transpose(m);
        const counts = new Map<string, { row: Scalar[]; n: number }>();
        for (const row of m) {
          const k = keyOf(row);
          const e = counts.get(k);
          if (e) e.n++;
          else counts.set(k, { row, n: 1 });
        }
        const out: Matrix = [];
        for (const e of counts.values()) if (!once || e.n === 1) out.push(e.row);
        if (!out.length) return ERR.CALC;
        return byCol ? transpose(out) : out;
      },
    },
    SORT: {
      minArgs: 1,
      maxArgs: 4,
      arrayArgs: true,
      fn: (args, ctx) => {
        if (args[0] instanceof FormulaError) return args[0];
        const byCol = optBool(args, 3, ctx, false);
        if (byCol instanceof FormulaError) return byCol;
        let m = ctx.matrix(args[0]);
        if (byCol) m = transpose(m);
        const idxs = args.length > 1 && !ctx.isMissing(1) ? ctx.matrix(args[1]).flat() : [1];
        const ords = args.length > 2 && !ctx.isMissing(2) ? ctx.matrix(args[2]).flat() : [1];
        const keys: { col: Scalar[]; order: number }[] = [];
        for (let i = 0; i < idxs.length; i++) {
          const k = toNumber(idxs[i]);
          if (k instanceof FormulaError) return k;
          const o = toNumber(ords[Math.min(i, ords.length - 1)]);
          if (o instanceof FormulaError) return o;
          const ki = Math.trunc(k);
          if (ki < 1 || ki > m[0].length || (o !== 1 && o !== -1)) return ERR.VALUE;
          keys.push({ col: m.map((row) => row[ki - 1]), order: o });
        }
        const out = sortBy(m, keys);
        return byCol ? transpose(out) : out;
      },
    },
    SORTBY: {
      minArgs: 2,
      maxArgs: 255,
      arrayArgs: true,
      fn: (args, ctx) => {
        if (args[0] instanceof FormulaError) return args[0];
        const m = ctx.matrix(args[0]);
        const keys: { col: Scalar[]; order: number }[] = [];
        let byCol: boolean | null = null;
        for (let i = 1; i < args.length; i += 2) {
          const by = ctx.matrix(args[i]);
          const o = i + 1 < args.length ? toNumber(ctx.scalar(args[i + 1])) : 1;
          if (o instanceof FormulaError) return o;
          if (o !== 1 && o !== -1) return ERR.VALUE;
          const vertical = by[0].length === 1 && by.length === m.length;
          const horizontal = by.length === 1 && by[0].length === m[0].length;
          if (!vertical && !horizontal) return ERR.VALUE;
          const thisByCol = !vertical;
          if (byCol !== null && byCol !== thisByCol) return ERR.VALUE;
          byCol = thisByCol;
          keys.push({ col: vertical ? by.map((r) => r[0]) : by[0], order: o });
        }
        if (byCol) return transpose(sortBy(transpose(m), keys));
        return sortBy(m, keys);
      },
    },
    FILTER: {
      minArgs: 2,
      maxArgs: 3,
      arrayArgs: true,
      fn: (args, ctx) => {
        if (args[0] instanceof FormulaError) return args[0];
        if (args[1] instanceof FormulaError) return args[1];
        const m = ctx.matrix(args[0]);
        const inc = ctx.matrix(args[1]);
        const vertical = inc[0].length === 1 && inc.length === m.length;
        const horizontal = !vertical && inc.length === 1 && inc[0].length === m[0].length;
        if (!vertical && !horizontal) return ERR.VALUE;
        const flags = vertical ? inc.map((r) => r[0]) : inc[0];
        const keep: number[] = [];
        for (let i = 0; i < flags.length; i++) {
          const f = flags[i];
          if (f instanceof FormulaError) return f;
          if (typeof f === 'string') return ERR.VALUE;
          if (f === true || (typeof f === 'number' && f !== 0)) keep.push(i);
        }
        if (!keep.length) return args.length > 2 && !ctx.isMissing(2) ? args[2] : ERR.CALC;
        return vertical ? keep.map((i) => m[i]) : m.map((row) => keep.map((i) => row[i]));
      },
    },
  };
}

registerFunctions({
  VLOOKUP: { minArgs: 3, maxArgs: 4, arrayArgs: true, lift: [0, 2, 3], fn: lookupTable(false) },
  HLOOKUP: { minArgs: 3, maxArgs: 4, arrayArgs: true, lift: [0, 2, 3], fn: lookupTable(true) },
  LOOKUP: { minArgs: 2, maxArgs: 3, arrayArgs: true, lift: [0], fn: lookupFn },
  MATCH: { minArgs: 2, maxArgs: 3, arrayArgs: true, lift: [0, 2], fn: matchFn },
  XMATCH: { minArgs: 2, maxArgs: 4, arrayArgs: true, lift: [0, 2, 3], fn: xmatchFn },
  XLOOKUP: { minArgs: 3, maxArgs: 6, arrayArgs: true, lift: [0, 4, 5], fn: xlookupFn },
  INDEX: { minArgs: 2, maxArgs: 4, arrayArgs: true, fn: indexFn },
  CHOOSE: { minArgs: 2, maxArgs: 255, lazy: true, fn: chooseFn },
  ROW: { minArgs: 0, maxArgs: 1, fn: rowColFn(true) },
  COLUMN: { minArgs: 0, maxArgs: 1, fn: rowColFn(false) },
  ROWS: { minArgs: 1, arrayArgs: true, fn: ([a], ctx) => (a instanceof FormulaError ? a : gridOf(a, ctx, false).rows) },
  COLUMNS: { minArgs: 1, arrayArgs: true, fn: ([a], ctx) => (a instanceof FormulaError ? a : gridOf(a, ctx, false).cols) },
  ADDRESS: { minArgs: 2, maxArgs: 5, lift: true, fn: addressFn },
  ...arrayFunctions(),
});
