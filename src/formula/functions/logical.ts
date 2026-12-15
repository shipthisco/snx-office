/**
 * Logical functions beyond the core set (IF, AND, OR, NOT, IFERROR, TRUE, FALSE live in core.ts): XOR, IFNA, IFS,
 * SWITCH (lazy: unchosen branches are never evaluated).
 *
 * Also home of the shared *criteria predicates* (Excel's COUNTIF syntax: 5, ">5", "<>x", "a*", "~*", "=", "")
 * and the grid scanner used by SUMIF(S) (math.ts) and COUNTIF(S)/AVERAGEIF(S)/MAXIFS/MINIFS (stats.ts).
 *
 * PERFORMANCE: when the evaluation context exposes a recalculation `epoch` (a number that changes whenever any cell
 * may have changed), large referenced ranges are snapshotted once per epoch and equality criteria are answered from
 * a value -> positions hash index. A column of 10k `=COUNTIF($A$1:$A$100000, B1)` formulas then costs one scan of A
 * plus O(matches) per formula, instead of 10k full scans. Without an epoch every call scans (always correct).
 */
import { FormulaError, type FormulaHost, type Scalar } from '../types';
import { ERR, Ref, compareScalars, parseNumericText, toBoolean, type Matrix, type Value } from '../values';
import { MAX_COLS, MAX_ROWS } from '../refs';
import { registerFunctions, type FnContext, type LazyArg } from './registry';
import { forEachLogical, operandValue } from './helpers';

/** Trim binary noise to 15 significant digits (what Excel shows/compares). */
export function fix15(n: number): number {
  return n === 0 || !Number.isFinite(n) ? n : Number(n.toPrecision(15));
}

// ---- criteria ------------------------------------------------------------------------------------------------

/**
 * Compiled criterion. `eqKey` is set for pure equality criteria that never match a blank cell; such criteria can be
 * answered from a hash index of the range (see valueKeys).
 */
export type Matcher = ((v: Scalar) => boolean) & { eqKey?: string };

const numKey = (n: number): string => 'n' + String(fix15(n));

function withKey(m: Matcher, key: string): Matcher {
  m.eqKey = key;
  return m;
}

/** 15-significant-digit numeric equality (Excel's comparison tolerance). */
function numEq(a: number, b: number): boolean {
  if (a === b) return true;
  return Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b)) * 1e-15;
}

const ERROR_CODES = new Set(['#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!', '#SPILL!', '#CALC!']);

/** Wildcard pattern (* ? with ~ escape) -> anchored case-insensitive RegExp, or null when it has no wildcards. */
function wildcardRegex(pattern: string): RegExp | null {
  if (!/[*?~]/.test(pattern)) return null;
  let src = '';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length && '*?~'.includes(pattern[i + 1])) {
      src += '\\' + pattern[++i];
    } else if (ch === '*') src += '[\\s\\S]*';
    else if (ch === '?') src += '[\\s\\S]';
    else src += ch.replace(/[.+^${}()|[\]\\/-]/g, '\\$&');
  }
  return new RegExp('^' + src + '$', 'i');
}

function numericMatcher(op: string, n: number): Matcher {
  // Equality also matches numeric text cells (Excel converts them); ordering only looks at numbers.
  const eq = (v: Scalar): boolean => {
    if (typeof v === 'number') return numEq(v, n);
    if (typeof v === 'string') {
      const p = parseNumericText(v);
      return p !== null && numEq(p, n);
    }
    return false;
  };
  switch (op) {
    case '=':
      return withKey(eq, numKey(n));
    case '<>':
      return (v) => !eq(v);
    case '>':
      return (v) => typeof v === 'number' && v > n && !numEq(v, n);
    case '>=':
      return (v) => typeof v === 'number' && (v > n || numEq(v, n));
    case '<':
      return (v) => typeof v === 'number' && v < n && !numEq(v, n);
    default:
      return (v) => typeof v === 'number' && (v < n || numEq(v, n));
  }
}

function orderMatcher(op: string, cmp: (v: Scalar) => number | null): Matcher {
  return (v) => {
    const c = cmp(v);
    if (c === null) return false;
    return op === '>' ? c > 0 : op === '>=' ? c >= 0 : op === '<' ? c < 0 : c <= 0;
  };
}

function textMatcher(op: string, text: string): Matcher {
  const lower = text.toLowerCase();
  if (op === '=' || op === '<>') {
    const re = wildcardRegex(text);
    const eq: Matcher = re
      ? (v) => typeof v === 'string' && re.test(v)
      : (v) => typeof v === 'string' && (v.length === lower.length ? v.toLowerCase() === lower : false);
    if (op === '<>') return (v) => !eq(v);
    return re ? eq : withKey(eq, 't' + lower);
  }
  return orderMatcher(op, (v) => {
    if (typeof v !== 'string') return null;
    const x = v.toLowerCase();
    return x === lower ? 0 : x < lower ? -1 : 1;
  });
}

function buildMatcher(crit: Scalar): Matcher {
  if (crit === null) return numericMatcher('=', 0); // an empty criteria cell means 0
  if (typeof crit === 'number') return numericMatcher('=', crit);
  if (typeof crit === 'boolean') return withKey((v) => v === crit, crit ? 'b1' : 'b0');
  if (crit instanceof FormulaError) return withKey((v) => v instanceof FormulaError && v.code === crit.code, 'e' + crit.code);
  const m = /^(<>|>=|<=|=|>|<)?([\s\S]*)$/.exec(crit) as RegExpExecArray;
  const op = m[1] ?? '=';
  const rest = m[2];
  if (rest === '') {
    if (m[1] === undefined) return (v) => v === null || v === ''; // "" : blank or empty text
    if (op === '=') return (v) => v === null; // "=" : truly blank only
    if (op === '<>') return (v) => v !== null; // "<>" : anything non-blank
  }
  const n = parseNumericText(rest);
  if (n !== null) return numericMatcher(op, n);
  const up = rest.toUpperCase();
  if (up === 'TRUE' || up === 'FALSE') {
    const b = up === 'TRUE';
    if (op === '=') return withKey((v) => v === b, b ? 'b1' : 'b0');
    if (op === '<>') return (v) => v !== b;
    return orderMatcher(op, (v) => (typeof v === 'boolean' ? Number(v) - Number(b) : null));
  }
  if (ERROR_CODES.has(up)) {
    if (op === '=') return withKey((v) => v instanceof FormulaError && v.code === up, 'e' + up);
    if (op === '<>') return (v) => !(v instanceof FormulaError && v.code === up);
    return () => false;
  }
  return textMatcher(op, rest);
}

const matcherCache = new Map<string, Matcher>();

/** Compile an Excel criteria value (5, ">5", "<>x", "a*", "=", TRUE...) into a predicate. Compiled forms are cached. */
export function compileCriteria(crit: Scalar): Matcher {
  const key =
    crit === null ? 'b' : crit instanceof FormulaError ? 'e' + crit.code : (typeof crit)[0] + String(crit);
  let m = matcherCache.get(key);
  if (!m) {
    if (matcherCache.size > 2000) matcherCache.clear();
    m = buildMatcher(crit);
    matcherCache.set(key, m);
  }
  return m;
}

// ---- grids: uniform random access over refs and arrays --------------------------------------------------------

/**
 * A rectangular argument. `scanRows/scanCols` bound the part that may hold data (refs are clipped to the sheet's
 * used range); everything outside it is blank.
 */
export interface Grid {
  rows: number;
  cols: number;
  scanRows: number;
  scanCols: number;
  get(r: number, c: number): Scalar;
  /** Cached copy of the scanned area (refs only, when the context has an epoch). */
  snap?: Snapshot;
}

/** Values of a range's scanned area, row-major, valid for one recalculation epoch. */
export interface Snapshot {
  vals: Scalar[];
  cols: number;
  /** Number of times this snapshot was reused in its epoch. */
  hits: number;
  index: Map<string, number[]> | null;
}

interface HostCache {
  epoch: number;
  map: Map<string, Snapshot>;
  cells: number;
}

const snapCaches = new WeakMap<FormulaHost, HostCache>();
/** Ranges smaller than this are cheap to rescan; not worth caching. */
const SNAPSHOT_MIN_CELLS = 256;
/** Upper bound on cached cells per workbook and epoch (memory guard). */
const SNAPSHOT_MAX_CELLS = 8_000_000;

/** The context's recalculation epoch, when the engine provides one (see file header). */
function epochOf(ctx: FnContext): number | undefined {
  const e = (ctx as FnContext & { readonly epoch?: unknown }).epoch;
  return typeof e === 'number' ? e : undefined;
}

/** Snapshot of sheet!(r1,c1) + (rows x cols), shared by every formula evaluated in the same epoch. */
export function rangeSnapshot(ctx: FnContext, sheet: string, r1: number, c1: number, rows: number, cols: number): Snapshot | null {
  const epoch = epochOf(ctx);
  const n = rows * cols;
  if (epoch === undefined || n < SNAPSHOT_MIN_CELLS || n > SNAPSHOT_MAX_CELLS) return null;
  let hc = snapCaches.get(ctx.host);
  if (!hc || hc.epoch !== epoch) {
    hc = { epoch, map: new Map(), cells: 0 };
    snapCaches.set(ctx.host, hc);
  }
  const key = sheet + '\u0000' + r1 + ',' + c1 + ',' + rows + ',' + cols;
  let snap = hc.map.get(key);
  if (snap) {
    snap.hits++;
    return snap;
  }
  const vals: Scalar[] = new Array(n);
  let i = 0;
  for (let r = 0; r < rows; r++) for (let c = 0; c < cols; c++) vals[i++] = ctx.cell(sheet, r1 + r, c1 + c);
  if (hc.cells + n > SNAPSHOT_MAX_CELLS) {
    hc.map.clear();
    hc.cells = 0;
  }
  snap = { vals, cols, hits: 0, index: null };
  hc.map.set(key, snap);
  hc.cells += n;
  return snap;
}

/** Hash keys under which a cell value is found by equality criteria (numeric text is also filed as a number). */
function valueKeys(v: Scalar, add: (key: string) => void): void {
  if (typeof v === 'number') add(numKey(v));
  else if (typeof v === 'string') {
    add('t' + v.toLowerCase());
    const n = v === '' ? null : parseNumericText(v);
    if (n !== null) add(numKey(n));
  } else if (typeof v === 'boolean') add(v ? 'b1' : 'b0');
  else if (v instanceof FormulaError) add('e' + v.code);
}

/** value key -> ascending positions in the snapshot (built on first use). */
function snapshotIndex(snap: Snapshot): Map<string, number[]> {
  if (snap.index) return snap.index;
  const index = new Map<string, number[]>();
  const { vals } = snap;
  let pos = 0;
  const add = (key: string): void => {
    const list = index.get(key);
    if (list) {
      if (list[list.length - 1] !== pos) list.push(pos);
    } else index.set(key, [pos]);
  };
  for (; pos < vals.length; pos++) if (vals[pos] !== null) valueKeys(vals[pos], add);
  snap.index = index;
  return index;
}

export function toGrid(v: Value, ctx: FnContext): Grid | FormulaError {
  if (v instanceof Ref) {
    const used = ctx.host.getUsedRange(v.sheet);
    const rows = v.rows;
    const cols = v.cols;
    const { sheet, r1, c1 } = v;
    const scanRows = Math.max(0, Math.min(rows, used.rows - r1));
    const scanCols = Math.max(0, Math.min(cols, used.cols - c1));
    const snap = rangeSnapshot(ctx, sheet, r1, c1, scanRows, scanCols);
    if (snap) {
      const vals = snap.vals;
      const get = (r: number, c: number): Scalar => (r < scanRows && c < scanCols ? vals[r * scanCols + c] : null);
      return { rows, cols, scanRows, scanCols, get, snap };
    }
    return { rows, cols, scanRows, scanCols, get: (r, c) => ctx.cell(sheet, r1 + r, c1 + c) };
  }
  if (v instanceof FormulaError) return v;
  const m: Matrix = Array.isArray(v) ? v : [[v]];
  const rows = m.length;
  const cols = m[0].length;
  return { rows, cols, scanRows: rows, scanCols: cols, get: (r, c) => (r < rows && c < cols ? m[r][c] : null) };
}

/** Excel's SUMIF/AVERAGEIF quirk: the result range takes the shape of the criteria range from its top-left cell. */
export function resizedGrid(v: Value, rows: number, cols: number, ctx: FnContext): Grid | FormulaError {
  if (v instanceof Ref) {
    const r2 = Math.min(MAX_ROWS - 1, v.r1 + rows - 1);
    const c2 = Math.min(MAX_COLS - 1, v.c1 + cols - 1);
    const g = toGrid(new Ref(v.sheet, v.r1, v.c1, r2, c2), ctx) as Grid;
    return { ...g, rows, cols };
  }
  const g = toGrid(v, ctx);
  if (g instanceof FormulaError) return g;
  return { ...g, rows, cols };
}

/**
 * Visit every position where all criteria match. `onMatch(r, c)` may return false to stop early.
 * Only the area that can hold data is scanned; returns the number of never-visited positions that match too
 * (they are blank in every grid, so they matter only when every criterion accepts a blank cell — COUNTIF(A:A,"")).
 */
export function scanCriteria(
  ranges: Grid[],
  matchers: Matcher[],
  extra: Grid[],
  onMatch: (r: number, c: number) => void | boolean,
): number {
  const first = ranges[0];
  let sr = 0;
  let sc = 0;
  for (const g of ranges) {
    if (g.scanRows > sr) sr = g.scanRows;
    if (g.scanCols > sc) sc = g.scanCols;
  }
  for (const g of extra) {
    if (g.scanRows > sr) sr = g.scanRows;
    if (g.scanCols > sc) sc = g.scanCols;
  }
  sr = Math.min(sr, first.rows);
  sc = Math.min(sc, first.cols);
  const k = ranges.length;
  // Indexed path: an equality criterion over a range already scanned in this epoch -> visit only its matches.
  for (let i = 0; i < k; i++) {
    const key = matchers[i].eqKey;
    const snap = ranges[i].snap;
    if (key === undefined || !snap || snap.hits === 0) continue;
    const positions = snapshotIndex(snap).get(key);
    if (!positions) return 0;
    const w = snap.cols;
    for (const p of positions) {
      const r = (p / w) | 0;
      const c = p - r * w;
      let ok = true;
      for (let j = 0; j < k; j++)
        if (j !== i && !matchers[j](ranges[j].get(r, c))) {
          ok = false;
          break;
        }
      if (ok && onMatch(r, c) === false) break;
    }
    return 0; // an eqKey criterion never matches blanks, so no blank tail
  }
  if (k === 1) {
    const g = first;
    const m = matchers[0];
    outer1: for (let r = 0; r < sr; r++)
      for (let c = 0; c < sc; c++) if (m(g.get(r, c)) && onMatch(r, c) === false) break outer1;
  } else {
    outer: for (let r = 0; r < sr; r++)
      for (let c = 0; c < sc; c++) {
        let ok = true;
        for (let i = 0; i < k; i++)
          if (!matchers[i](ranges[i].get(r, c))) {
            ok = false;
            break;
          }
        if (ok && onMatch(r, c) === false) break outer;
      }
  }
  const tail = first.rows * first.cols - sr * sc;
  if (tail === 0) return 0;
  for (const m of matchers) if (!m(null)) return 0;
  return tail;
}

/**
 * Parse (range, criteria) pairs starting at args[start] for the *IFS functions. All ranges must share one shape.
 */
export function criteriaPairs(
  args: Value[],
  start: number,
  ctx: FnContext,
  shape?: Grid,
): { ranges: Grid[]; matchers: Matcher[] } | FormulaError {
  if ((args.length - start) % 2 !== 0 || args.length - start < 2) return ERR.VALUE;
  const ranges: Grid[] = [];
  const matchers: Matcher[] = [];
  for (let i = start; i < args.length; i += 2) {
    const g = toGrid(args[i], ctx);
    if (g instanceof FormulaError) return g;
    const ref = shape ?? ranges[0];
    if (ref && (g.rows !== ref.rows || g.cols !== ref.cols)) return ERR.VALUE;
    ranges.push(g);
    matchers.push(compileCriteria(args[i + 1] as Scalar));
  }
  return { ranges, matchers };
}

/** Indexes 1,3,5... (criteria of COUNTIFS) or 2,4,6... (SUMIFS): lifted so criteria arrays give array results. */
export function oddIndexes(from: number): number[] {
  const out: number[] = [];
  for (let i = from; i < 256; i += 2) out.push(i);
  return out;
}


// ---- logical functions ------------------------------------------------------------------------------------------

type Operand = Scalar | Matrix;

/** Element (r, c) of an operand with Excel broadcasting (1-wide dims stretch, out of range -> #N/A). */
function at(v: Operand, r: number, c: number): Scalar {
  if (!Array.isArray(v)) return v;
  const rr = v.length === 1 ? 0 : r;
  const cc = v[0].length === 1 ? 0 : c;
  return rr < v.length && cc < v[0].length ? v[rr][cc] : ERR.NA;
}

/**
 * Element-wise evaluation for array conditions: `pick(get, r, c)` reads operands through `get(i)`, which evaluates
 * argument i at most once.
 */
function elementwise(
  shapeOf: Matrix,
  args: LazyArg[],
  ctx: FnContext,
  seedIndex: number,
  pick: (get: (i: number) => Operand, r: number, c: number) => Scalar,
): Matrix {
  const cache: (Operand | undefined)[] = [];
  cache[seedIndex] = shapeOf;
  const get = (i: number): Operand => (cache[i] ??= operandValue(args[i](), ctx));
  return shapeOf.map((row, r) => row.map((_x, c) => pick(get, r, c)));
}

function lazyIfNa([value, alt]: LazyArg[], ctx: FnContext): Value {
  const raw = value();
  if (raw instanceof Ref && !raw.isCell && !ctx.arrayMode) {
    const s = ctx.scalar(raw);
    return s instanceof FormulaError && s.code === '#N/A' ? keepRef(alt(), ctx) : raw;
  }
  const v = operandValue(raw, ctx);
  const isNa = (x: Scalar): boolean => x instanceof FormulaError && x.code === '#N/A';
  if (!Array.isArray(v)) return isNa(v) ? keepRef(alt(), ctx) : v;
  let a: Operand | undefined;
  return v.map((row, r) =>
    row.map((x, c) => {
      if (!isNa(x)) return x;
      a ??= operandValue(alt(), ctx);
      return at(a, r, c);
    }),
  );
}

function keepRef(v: Value, ctx: FnContext): Value {
  return v instanceof Ref ? v : operandValue(v, ctx);
}

function lazyIfs(args: LazyArg[], ctx: FnContext): Value {
  if (args.length % 2 !== 0) return ERR.VALUE;
  for (let i = 0; i < args.length; i += 2) {
    const cond = operandValue(args[i](), ctx);
    if (Array.isArray(cond)) {
      // Array condition: finish element-wise from here on.
      return elementwise(cond, args, ctx, i, (get, r, c) => {
        for (let j = i; j < args.length; j += 2) {
          const b = toBoolean(at(get(j), r, c));
          if (b instanceof FormulaError) return b;
          if (b) return at(get(j + 1), r, c);
        }
        return ERR.NA;
      });
    }
    const b = toBoolean(cond);
    if (b instanceof FormulaError) return b;
    if (b) return keepRef(args[i + 1](), ctx);
  }
  return ERR.NA;
}

function lazySwitch(args: LazyArg[], ctx: FnContext): Value {
  const hasDefault = (args.length - 1) % 2 === 1;
  const pairEnd = hasDefault ? args.length - 1 : args.length;
  const expr = operandValue(args[0](), ctx);
  if (Array.isArray(expr)) {
    return elementwise(expr, args, ctx, 0, (get, r, c) => {
      const x = at(expr, r, c);
      if (x instanceof FormulaError) return x;
      for (let j = 1; j < pairEnd; j += 2) {
        const cmp = compareScalars(x, at(get(j), r, c));
        if (cmp instanceof FormulaError) return cmp;
        if (cmp === 0) return at(get(j + 1), r, c);
      }
      return hasDefault ? at(get(args.length - 1), r, c) : ERR.NA;
    });
  }
  if (expr instanceof FormulaError) return expr;
  for (let j = 1; j < pairEnd; j += 2) {
    const v = operandValue(args[j](), ctx);
    const cmp = compareScalars(expr, Array.isArray(v) ? v[0][0] : v);
    if (cmp instanceof FormulaError) return cmp;
    if (cmp === 0) return keepRef(args[j + 1](), ctx);
  }
  return hasDefault ? keepRef(args[args.length - 1](), ctx) : ERR.NA;
}

registerFunctions({
  XOR: {
    minArgs: 1,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      let trues = 0;
      const r = forEachLogical(args, ctx, (b) => {
        if (b) trues++;
      });
      if (r instanceof FormulaError) return r;
      return r === 0 ? ERR.VALUE : trues % 2 === 1;
    },
  },
  IFNA: { minArgs: 2, lazy: true, fn: lazyIfNa },
  IFS: { minArgs: 2, maxArgs: 254, lazy: true, fn: lazyIfs },
  SWITCH: { minArgs: 3, maxArgs: 254, lazy: true, fn: lazySwitch },
});
