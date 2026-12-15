/**
 * AST evaluator with Excel semantics: coercion, error propagation, ranges as references, implicit intersection
 * outside array context and element-wise broadcasting inside it.
 */
import { FormulaError, type FormulaHost, type Scalar } from './types';
import type { Node } from './parser';
import { MAX_COLS, MAX_ROWS } from './refs';
import type { RefSpec } from './refs';
import { getFunction, type FnContext, type LazyArg, type ResolvedFunctionDef } from './functions/registry';
import { ERR, Ref, compareScalars, num, toNumber, toText, type Matrix, type Value } from './values';
import { jsDateToSerial, toSystemSerial } from './dates';
import { placeRef } from './template';
import type { RangeStats } from './aggcache';

/** Services the evaluator needs from the engine. */
export interface EvalEnv {
  readonly host: FormulaHost;
  /** Cell value; canonical sheet name. */
  readCell(sheet: string, row: number, col: number): Scalar;
  /** Canonical sheet name for a name as written, or null if no such sheet. */
  resolveSheet(name: string): string | null;
  /** Parsed defined name, or null if undefined/invalid. */
  nameNode(name: string): Node | null;
  /** Parse ref text (for INDIRECT); may use a cache. */
  parse(text: string): Node;
  /** Calculation pass id (changes whenever cells may have changed); enables per-pass function caches. */
  readonly calcId?: number;
  /** Cached aggregates of a (clipped) range for this pass, or null to scan directly. */
  rangeStats?(sheet: string, r1: number, c1: number, r2: number, c2: number): RangeStats | null;
}

const MAX_NAME_DEPTH = 32;

function arith(op: string, x: Scalar, y: Scalar): Scalar {
  const a = toNumber(x);
  if (a instanceof FormulaError) return a;
  const b = toNumber(y);
  if (b instanceof FormulaError) return b;
  switch (op) {
    case '+':
      return num(a + b);
    case '-':
      return num(a - b);
    case '*':
      return num(a * b);
    case '/':
      return b === 0 ? ERR.DIV0 : num(a / b);
    default: // ^
      if (a === 0 && b === 0) return ERR.NUM;
      if (a === 0 && b < 0) return ERR.DIV0;
      return num(Math.pow(a, b));
  }
}

function binaryScalar(op: string, x: Scalar, y: Scalar): Scalar {
  switch (op) {
    case '+':
    case '-':
    case '*':
    case '/':
    case '^':
      return arith(op, x, y);
    case '&': {
      const a = toText(x);
      if (a instanceof FormulaError) return a;
      const b = toText(y);
      if (b instanceof FormulaError) return b;
      return a + b;
    }
    default: {
      const c = compareScalars(x, y);
      if (c instanceof FormulaError) return c;
      switch (op) {
        case '=':
          return c === 0;
        case '<>':
          return c !== 0;
        case '<':
          return c < 0;
        case '>':
          return c > 0;
        case '<=':
          return c <= 0;
        default:
          return c >= 0;
      }
    }
  }
}

/** Element-wise combination with Excel broadcasting (1-wide dims stretch; out-of-range cells become #N/A). */
export function broadcast2(a: Scalar | Matrix, b: Scalar | Matrix, f: (x: Scalar, y: Scalar) => Scalar): Scalar | Matrix {
  const am = Array.isArray(a);
  const bm = Array.isArray(b);
  if (!am && !bm) return f(a as Scalar, b as Scalar);
  const ar = am ? (a as Matrix).length : 1;
  const ac = am ? (a as Matrix)[0].length : 1;
  const br = bm ? (b as Matrix).length : 1;
  const bc = bm ? (b as Matrix)[0].length : 1;
  const rows = Math.max(ar, br);
  const cols = Math.max(ac, bc);
  const out: Matrix = new Array(rows);
  for (let r = 0; r < rows; r++) {
    const row: Scalar[] = new Array(cols);
    for (let c = 0; c < cols; c++) {
      const x = am ? pick(a as Matrix, ar, ac, r, c) : (a as Scalar);
      const y = bm ? pick(b as Matrix, br, bc, r, c) : (b as Scalar);
      row[c] = f(x, y);
    }
    out[r] = row;
  }
  return out;
}

function pick(m: Matrix, rows: number, cols: number, r: number, c: number): Scalar {
  const rr = rows === 1 ? 0 : r;
  const cc = cols === 1 ? 0 : c;
  if (rr >= rows || cc >= cols) return ERR.NA;
  return m[rr][cc];
}

function mapMatrix(m: Matrix, f: (x: Scalar) => Scalar): Matrix {
  return m.map((row) => row.map(f));
}

/**
 * One evaluation context per formula cell evaluation; implements the FnContext given to functions.
 */
export class EvalContext implements FnContext {
  arrayMode = false;
  private nameDepth = 0;
  /** Offset applied to relative references (non-zero when evaluating a shared template AST). */
  private dr = 0;
  private dc = 0;
  private missing: boolean[] | null = null;

  constructor(
    private readonly env: EvalEnv,
    public readonly sheet: string,
    public readonly row: number,
    public readonly col: number,
  ) {}

  get host(): FormulaHost {
    return this.env.host;
  }

  /** Per-pass cache key for functions (lookup indexes); undefined disables caching. */
  get calcId(): number | undefined {
    return this.env.calcId;
  }

  /** Same as calcId, under the name the criteria functions use. */
  get epoch(): number | undefined {
    return this.env.calcId;
  }

  /** Evaluate a template AST (see template.ts) for this cell: relative references move by (dr, dc). */
  withOrigin(dr: number, dc: number): this {
    this.dr = dr;
    this.dc = dc;
    return this;
  }

  /** Evaluate a formula's root node to a cell value (refs by implicit intersection, arrays top-left, blank->0). */
  evaluateTop(node: Node): Scalar {
    const v = this.evalNode(node);
    const s = this.scalar(v);
    return s === null ? 0 : s;
  }

  /** Evaluate for one-off previews: multi-cell refs become arrays. */
  evaluateValue(node: Node): Scalar | Matrix {
    const v = this.evalNode(node);
    if (v instanceof Ref) return v.isCell ? (this.cell(v.sheet, v.r1, v.c1) ?? 0) : this.matrix(v);
    return v === null ? 0 : v;
  }

  evalNode(node: Node): Value {
    switch (node.t) {
      case 'num':
        return node.v;
      case 'str':
        return node.v;
      case 'bool':
        return node.v;
      case 'err':
        return new FormulaError(node.v);
      case 'missing':
        return null;
      case 'ref':
        return this.refValue(node.ref);
      case 'arr':
        return node.v;
      case 'name':
        return this.evalName(node.name);
      case 'func':
        return this.call(node.name, node.args);
      case 'union':
        return ERR.VALUE;
      case 'un':
        return this.unary(node.op, node.a);
      case 'bin':
        if (node.op === ':') return this.rangeOp(this.evalNode(node.a), this.evalNode(node.b));
        if (node.op === ' ') return this.intersectOp(this.evalNode(node.a), this.evalNode(node.b));
        return this.binary(node.op, node.a, node.b);
    }
  }

  // ---- references -------------------------------------------------------------------------------------------

  refValue(spec: RefSpec): Ref | FormulaError {
    if (spec.sheet2 !== undefined) return ERR.REF; // 3D references are not supported
    let sheet = this.sheet;
    if (spec.sheet !== null) {
      const s = this.env.resolveSheet(spec.sheet);
      if (s === null) return ERR.REF;
      sheet = s;
    }
    if (this.dr === 0 && this.dc === 0) return new Ref(sheet, spec.r1, spec.c1, spec.r2, spec.c2);
    const p = placeRef(spec, this.dr, this.dc);
    return p ? new Ref(sheet, p[0], p[1], p[2], p[3]) : ERR.REF;
  }

  /** Evaluate a node that is not part of the formula's template (defined names, INDIRECT text). */
  private absolute<V>(fn: () => V): V {
    const dr = this.dr;
    const dc = this.dc;
    if (dr === 0 && dc === 0) return fn();
    this.dr = this.dc = 0;
    try {
      return fn();
    } finally {
      this.dr = dr;
      this.dc = dc;
    }
  }

  cell(sheet: string, row: number, col: number): Scalar {
    return this.env.readCell(sheet, row, col);
  }

  ref(sheet: string | null, r1: number, c1: number, r2: number, c2: number): Ref | FormulaError {
    let s = this.sheet;
    if (sheet !== null) {
      const resolved = this.env.resolveSheet(sheet);
      if (resolved === null) return ERR.REF;
      s = resolved;
    }
    if (r1 < 0 || c1 < 0 || r2 >= MAX_ROWS || c2 >= MAX_COLS || r1 > r2 || c1 > c2) return ERR.REF;
    return new Ref(s, r1, c1, r2, c2);
  }

  refFromText(text: string): Ref | FormulaError {
    let node: Node;
    try {
      node = this.env.parse(text);
    } catch {
      return ERR.REF;
    }
    if (node.t !== 'ref' && node.t !== 'name' && !(node.t === 'bin' && node.op === ':')) return ERR.REF;
    const v = this.absolute(() => this.evalNode(node));
    return v instanceof Ref ? v : ERR.REF;
  }

  private evalName(name: string): Value {
    const node = this.env.nameNode(name);
    if (!node) return ERR.NAME;
    if (this.nameDepth > MAX_NAME_DEPTH) return ERR.REF;
    this.nameDepth++;
    try {
      return this.absolute(() => this.evalNode(node));
    } finally {
      this.nameDepth--;
    }
  }

  private rangeOp(a: Value, b: Value): Value {
    if (a instanceof FormulaError) return a;
    if (b instanceof FormulaError) return b;
    if (!(a instanceof Ref) || !(b instanceof Ref)) return ERR.VALUE;
    if (a.sheet !== b.sheet) return ERR.REF;
    return new Ref(a.sheet, Math.min(a.r1, b.r1), Math.min(a.c1, b.c1), Math.max(a.r2, b.r2), Math.max(a.c2, b.c2));
  }

  private intersectOp(a: Value, b: Value): Value {
    if (a instanceof FormulaError) return a;
    if (b instanceof FormulaError) return b;
    if (!(a instanceof Ref) || !(b instanceof Ref)) return ERR.VALUE;
    if (a.sheet !== b.sheet) return ERR.NULL;
    const r1 = Math.max(a.r1, b.r1);
    const r2 = Math.min(a.r2, b.r2);
    const c1 = Math.max(a.c1, b.c1);
    const c2 = Math.min(a.c2, b.c2);
    if (r1 > r2 || c1 > c2) return ERR.NULL;
    return new Ref(a.sheet, r1, c1, r2, c2);
  }

  /** Clip a ref to the used range of its sheet (cells outside are blank). Returns null when empty. */
  private clip(ref: Ref): { r2: number; c2: number } | null {
    const used = this.env.host.getUsedRange(ref.sheet);
    const r2 = Math.min(ref.r2, used.rows - 1);
    const c2 = Math.min(ref.c2, used.cols - 1);
    if (r2 < ref.r1 || c2 < ref.c1) return null;
    return { r2, c2 };
  }

  // ---- value shaping ---------------------------------------------------------------------------------------

  scalar(v: Value): Scalar {
    if (v instanceof Ref) {
      if (v.isCell) return this.cell(v.sheet, v.r1, v.c1);
      if (v.c1 === v.c2 && this.row >= v.r1 && this.row <= v.r2 && v.sheet === this.sheet)
        return this.cell(v.sheet, this.row, v.c1);
      if (v.r1 === v.r2 && this.col >= v.c1 && this.col <= v.c2 && v.sheet === this.sheet)
        return this.cell(v.sheet, v.r1, this.col);
      // Excel 365 intersects across sheets too, by position
      if (v.sheet !== this.sheet) {
        if (v.c1 === v.c2 && this.row >= v.r1 && this.row <= v.r2) return this.cell(v.sheet, this.row, v.c1);
        if (v.r1 === v.r2 && this.col >= v.c1 && this.col <= v.c2) return this.cell(v.sheet, v.r1, this.col);
      }
      return ERR.VALUE;
    }
    if (Array.isArray(v)) return v[0][0];
    return v;
  }

  matrix(v: Value): Matrix {
    if (v instanceof Ref) {
      let r2 = v.r2;
      let c2 = v.c2;
      if (r2 === MAX_ROWS - 1 || c2 === MAX_COLS - 1) {
        const clip = this.clip(v);
        if (!clip) return [[null]];
        r2 = clip.r2;
        c2 = clip.c2;
      }
      const out: Matrix = new Array(r2 - v.r1 + 1);
      for (let r = v.r1; r <= r2; r++) {
        const row: Scalar[] = new Array(c2 - v.c1 + 1);
        for (let c = v.c1; c <= c2; c++) row[c - v.c1] = this.cell(v.sheet, r, c);
        out[r - v.r1] = row;
      }
      return out;
    }
    if (Array.isArray(v)) return v;
    return [[v]];
  }

  forEach(v: Value, fn: (value: Scalar, r: number, c: number) => void | boolean): void {
    if (v instanceof Ref) {
      const clip = this.clip(v);
      if (!clip) return;
      for (let r = v.r1; r <= clip.r2; r++)
        for (let c = v.c1; c <= clip.c2; c++) if (fn(this.cell(v.sheet, r, c), r - v.r1, c - v.c1) === false) return;
      return;
    }
    if (Array.isArray(v)) {
      for (let r = 0; r < v.length; r++) {
        const row = v[r];
        for (let c = 0; c < row.length; c++) if (fn(row[c], r, c) === false) return;
      }
      return;
    }
    fn(v, 0, 0);
  }

  rangeStats(ref: Ref): RangeStats | null {
    const env = this.env;
    if (!env.rangeStats || ref.isCell) return null;
    const clip = this.clip(ref);
    if (!clip) return null;
    return env.rangeStats(ref.sheet, ref.r1, ref.c1, clip.r2, clip.c2);
  }

  isMissing(i: number): boolean {
    return this.missing !== null && this.missing[i] === true;
  }

  now(): number {
    return toSystemSerial(jsDateToSerial(new Date()));
  }

  // ---- operators -------------------------------------------------------------------------------------------

  /** Operand of an operator: refs become scalars (implicit intersection) or arrays (array mode). */
  private operand(node: Node): Scalar | Matrix {
    if (node.t === 'ref' && node.ref.kind === 'cell' && node.ref.sheet2 === undefined) {
      const spec = node.ref;
      const r = spec.ar1 ? spec.r1 : spec.r1 + this.dr;
      const c = spec.ac1 ? spec.c1 : spec.c1 + this.dc;
      if (r < 0 || c < 0 || r >= MAX_ROWS || c >= MAX_COLS) return ERR.REF;
      if (spec.sheet === null) return this.cell(this.sheet, r, c);
      const s = this.env.resolveSheet(spec.sheet);
      return s === null ? ERR.REF : this.cell(s, r, c);
    }
    return this.shape(this.evalNode(node));
  }

  private shape(v: Value): Scalar | Matrix {
    if (v instanceof Ref) {
      if (v.isCell) return this.cell(v.sheet, v.r1, v.c1);
      return this.arrayMode ? this.matrix(v) : this.scalar(v);
    }
    return v;
  }

  private binary(op: string, an: Node, bn: Node): Value {
    const a = this.operand(an);
    const b = this.operand(bn);
    if (!Array.isArray(a) && !Array.isArray(b)) return binaryScalar(op, a, b);
    return broadcast2(a, b, (x, y) => binaryScalar(op, x, y));
  }

  private unary(op: string, an: Node): Value {
    if (op === '@') return this.scalar(this.evalNode(an));
    const a = this.operand(an);
    const f = (x: Scalar): Scalar => {
      if (op === '+') return x;
      const n = toNumber(x);
      if (n instanceof FormulaError) return n;
      return op === '-' ? -n : n / 100;
    };
    return Array.isArray(a) ? mapMatrix(a, f) : f(a);
  }

  // ---- function calls --------------------------------------------------------------------------------------

  private call(name: string, argNodes: Node[]): Value {
    const def = getFunction(name);
    if (!def) return ERR.NAME;
    const argc = argNodes.length;
    if (argc < def.minArgs || argc > def.maxArgs) return ERR.VALUE;
    const prevMode = this.arrayMode;
    if (def.arrayArgs) this.arrayMode = true;
    try {
      if (def.lazy) {
        const thunks: LazyArg[] = argNodes.map((n) => () => this.evalNode(n));
        return def.fn(thunks, this);
      }
      return this.callEager(def, argNodes);
    } finally {
      this.arrayMode = prevMode;
    }
  }

  private callEager(def: ResolvedFunctionDef & { lazy?: false }, argNodes: Node[]): Value {
    const args: Value[] = [];
    let missing: boolean[] | null = null;
    for (let i = 0; i < argNodes.length; i++) {
      const n = argNodes[i];
      if (n.t === 'union' && def.arrayArgs) {
        for (const item of n.items) args.push(this.evalNode(item));
        continue;
      }
      if (n.t === 'missing') {
        missing ??= [];
        missing[args.length] = true;
      }
      args.push(this.evalNode(n));
    }
    if (def.liftSet !== null) return this.liftCall(def, args, missing);
    const prevMissing = this.missing;
    this.missing = missing;
    try {
      return def.fn(args, this);
    } finally {
      this.missing = prevMissing;
    }
  }

  private liftCall(def: ResolvedFunctionDef & { lazy?: false }, args: Value[], missing: boolean[] | null): Value {
    const lifted = def.liftSet;
    let rows = 0;
    let cols = 0;
    for (let i = 0; i < args.length; i++) {
      if (lifted !== 'all' && !lifted?.has(i)) continue;
      const v = this.shape(args[i]);
      args[i] = v;
      if (Array.isArray(v)) {
        rows = Math.max(rows, v.length);
        cols = Math.max(cols, v[0].length);
      }
    }
    const prevMissing = this.missing;
    this.missing = missing;
    try {
      if (rows === 0) return def.fn(args, this);
      const out: Matrix = new Array(rows);
      for (let r = 0; r < rows; r++) {
        const row: Scalar[] = new Array(cols);
        for (let c = 0; c < cols; c++) {
          const cellArgs = args.map((a, i) => {
            if (!Array.isArray(a) || (lifted !== 'all' && !lifted?.has(i))) return a;
            return pick(a, a.length, a[0].length, r, c);
          });
          const res = def.fn(cellArgs, this);
          row[c] = res instanceof Ref || Array.isArray(res) ? this.scalar(res) : res;
        }
        out[r] = row;
      }
      return out;
    } finally {
      this.missing = prevMissing;
    }
  }
}

