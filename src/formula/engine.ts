/**
 * FormulaEngine: parse cache, dependency graph with a spatial range index, incremental recalculation in
 * topological order, circular-reference detection, volatile functions and reference rewriting.
 *
 * Usage (see FormulaEngineApi in types.ts):
 *   const engine = new FormulaEngine(host);
 *   engine.rebuild();                  // after load
 *   engine.setCell(addr);              // after the model changed a value or formula -> changed formula cells
 *   const edits = engine.shift(...);   // structural change: graph is re-keyed immediately; write edits
 *   engine.recalc();                   //   back to the model, then recalc to refresh affected values
 *
 * Circular references evaluate to 0, like Excel with iterative calculation off; circularCells() lists them so
 * the UI can warn. (#CIRC! is not a valid file error value.)
 * Hosts may implement the optional `valueAt(sheet,row,col)` (FastFormulaHost) to avoid allocating an address
 * per cell read.
 */
import { type CellAddress, type FormulaEngineApi, type FormulaHost, type Scalar } from './types';
import './functions';
import { parseFormula, type Node } from './parser';
import { EvalContext, type EvalEnv } from './evaluator';
import { RangeIndex, type RangeEntry } from './rangeindex';
import { AggregateCache, type CellReader, type RangeStats } from './aggcache';
import { cellKey, collectDeps, decodeKey, topoOrder } from './deps';
import { ERR, sameScalar, type Matrix } from './values';
import { withDateSystem } from './dates';
import { BASE_COL, BASE_ROW, templateText } from './template';
import { renameSheetInFormula, shiftFormula, shiftIndex, translateFormulaBy } from './rewrite';

export interface FastFormulaHost extends FormulaHost {
  /** Optional fast path equal to getValue({ sheet, row, col }). */
  valueAt?(sheet: string, row: number, col: number): Scalar;
}

interface FormulaEntry {
  key: number;
  addr: CellAddress;
  sid: number;
  text: string;
  ast: Node | null;
  cells: number[];
  ranges: RangeEntry[];
  volatile: boolean;
  names: boolean;
  /** Offset of the shared template AST (template.ts); 0 when the AST is the formula's own. */
  dr: number;
  dc: number;
}

export interface FormulaEdit {
  /** Address of the formula after the operation. */
  addr: CellAddress;
  /** New formula text (no leading '='). */
  formula: string;
  /** Address before the operation (differs from addr when the cell itself moved). */
  from: CellAddress;
}

const PARSE_CACHE_LIMIT = 200000;
const EMPTY: number[] = [];
const EMPTY_RANGES: RangeEntry[] = [];
/** Shared by all engines so per-pass caches (module-level in the function library) never collide. */
let passCounter = 0;

export class FormulaEngine implements FormulaEngineApi, EvalEnv, CellReader {
  readonly host: FormulaHost;
  private readonly valueAt: (sheet: string, row: number, col: number) => Scalar;
  private readonly formulas = new Map<number, FormulaEntry>();
  /** precedent cell key -> dependent formula keys */
  /** precedent cell key -> dependent formula key, or a Set when several (most cells have one dependent). */
  private readonly cellDeps = new Map<number, number | Set<number>>();
  private readonly ranges = new RangeIndex();
  private readonly volatile = new Set<number>();
  private readonly circular = new Set<number>();
  /** Formulas needing recalculation at the next recalc()/setCell() (after shift/rename). */
  private readonly dirty = new Set<number>();
  private readonly parseCache = new Map<string, Node | null>();
  private readonly nameCache = new Map<string, Node | null>();
  // sheets: lower-case name -> id / canonical name; exact name -> id cache for the hot path
  private readonly sheetIds = new Map<string, number>();
  private readonly sheetExact = new Map<string, number>();
  private readonly canonical = new Map<string, string>();
  private sheetSignature = '';
  private nextSid = 0;
  // recalculation state
  private readonly pending = new Set<number>();
  private readonly evaluating = new Set<number>();
  private changed: CellAddress[] | null = null;
  /**
   * Calculation pass id, bumped by every public entry point that may observe changed cells. Functions use
   * it (ctx.calcId / ctx.epoch) to share per-pass caches such as lookup indexes and criteria snapshots.
   */
  private pass = 0;
  /** Set when a read hit a cell that is being evaluated (circular reference); see AggregateCache. */
  circHit = false;
  private readonly aggregates = new AggregateCache(this);

  get calcId(): number {
    return this.pass;
  }

  constructor(host: FormulaHost) {
    this.host = host;
    const fast = host as FastFormulaHost;
    this.valueAt =
      typeof fast.valueAt === 'function'
        ? fast.valueAt.bind(host)
        : (sheet, row, col) => host.getValue({ sheet, row, col });
    this.refreshSheets();
  }

  // ---- public API ------------------------------------------------------------------------------------------

  /**
   * Parse every formula and build the dependency graph. By default every formula is computed. With
   * `trustCached` (a file saved by a spreadsheet app without fullCalcOnLoad) the cached values are kept and
   * only formulas without a cached value, their dependents and volatile cells are computed, like Excel.
   * Returns the formula cells whose value changed.
   */
  rebuild(opts: { trustCached?: boolean } = {}): CellAddress[] {
    this.pass = ++passCounter;
    this.formulas.clear();
    this.cellDeps.clear();
    this.ranges.clear();
    this.volatile.clear();
    this.circular.clear();
    this.dirty.clear();
    this.nameCache.clear();
    this.refreshSheets();
    this.host.forEachFormula((addr, formula) => {
      const sheet = this.canonical.get(addr.sheet.toLowerCase()) ?? addr.sheet;
      this.register({ sheet, row: addr.row, col: addr.col }, formula);
    });
    if (!opts.trustCached) return this.recalcFrom(this.formulas.keys());
    const roots: number[] = [];
    for (const e of this.formulas.values()) if (this.valueAt(e.addr.sheet, e.addr.row, e.addr.col) === null) roots.push(e.key);
    return this.recalcFrom(roots);
  }

  setCell(addr: CellAddress): CellAddress[] {
    this.pass = ++passCounter;
    this.refreshSheets();
    const sid = this.sidOf(addr.sheet);
    const key = cellKey(sid, addr.row, addr.col);
    const formula = this.host.getFormula(addr);
    const existing = this.formulas.get(key);
    if (formula !== null) {
      const text = stripEq(formula);
      if (!existing || existing.text !== text) {
        if (existing) this.unregister(existing);
        const sheet = this.canonical.get(addr.sheet.toLowerCase()) ?? addr.sheet;
        this.register({ sheet, row: addr.row, col: addr.col }, text);
      }
    } else if (existing) {
      this.unregister(existing);
      this.circular.delete(key);
    }
    return this.recalcFrom([key]);
  }

  /** Recalculate formulas made dirty by shift()/renameSheet() plus volatile cells. Returns changed cells. */
  recalc(): CellAddress[] {
    this.pass = ++passCounter;
    return this.recalcFrom([]);
  }

  /** Recalculate every formula (e.g. after defined names changed). */
  recalcAll(): CellAddress[] {
    this.pass = ++passCounter;
    this.nameCache.clear();
    return this.recalcFrom(this.formulas.keys());
  }

  /**
   * Defined names changed (edited, or shifted by an insert/delete): re-resolve the dependencies of every
   * formula using a name and recalculate them (and their dependents). Returns changed cells.
   */
  namesChanged(): CellAddress[] {
    this.pass = ++passCounter;
    this.nameCache.clear();
    const users: FormulaEntry[] = [];
    for (const e of this.formulas.values()) if (e.names) users.push(e);
    const keys: number[] = [];
    for (const e of users) {
      this.unregister(e);
      keys.push(this.register(e.addr, e.text).key);
    }
    return this.recalcFrom(keys);
  }

  evaluate(formula: string, at: CellAddress): Scalar | Scalar[][] {
    this.pass = ++passCounter;
    const ast = this.parseCached(stripEq(formula));
    if (!ast) return ERR.NAME;
    const sheet = this.canonical.get(at.sheet.toLowerCase()) ?? at.sheet;
    return withDateSystem(this.host.date1904 === true, () => new EvalContext(this, sheet, at.row, at.col).evaluateValue(ast) as Scalar | Matrix);
  }

  shift(sheet: string, axis: 'row' | 'col', index: number, count: number): FormulaEdit[] {
    this.pass = ++passCounter;
    if (count === 0) return [];
    const target = sheet.toLowerCase();
    const targetSid = this.sidOf(sheet);
    const edits: FormulaEdit[] = [];
    const next: { addr: CellAddress; text: string; dirty: boolean }[] = [];
    for (const e of this.formulas.values()) {
      let addr = e.addr;
      if (addr.sheet.toLowerCase() === target) {
        const pos = shiftIndex(axis === 'row' ? addr.row : addr.col, index, count);
        if (pos === null) continue; // the formula cell itself was deleted
        if (pos !== (axis === 'row' ? addr.row : addr.col))
          addr = axis === 'row' ? { ...addr, row: pos } : { ...addr, col: pos };
      }
      const text = shiftFormula(e.text, e.addr.sheet, sheet, axis, index, count);
      const textChanged = text !== e.text;
      if (textChanged) edits.push({ addr, formula: text, from: e.addr });
      const touchesRange = e.ranges.some((r) => r.sid === targetSid);
      next.push({ addr, text, dirty: textChanged || touchesRange || this.dirty.has(e.key) });
    }
    this.reRegisterAll(next);
    return edits;
  }

  renameSheet(oldName: string, newName: string): FormulaEdit[] {
    this.pass = ++passCounter;
    const oldLower = oldName.toLowerCase();
    const id = this.sheetIds.get(oldLower);
    if (id !== undefined) {
      this.sheetIds.delete(oldLower);
      this.sheetIds.set(newName.toLowerCase(), id);
    }
    this.canonical.delete(oldLower);
    this.canonical.set(newName.toLowerCase(), newName);
    this.sheetExact.clear();
    this.sheetSignature = '';
    this.nameCache.clear();
    const edits: FormulaEdit[] = [];
    const next: { addr: CellAddress; text: string; dirty: boolean }[] = [];
    for (const e of this.formulas.values()) {
      const addr = e.addr.sheet.toLowerCase() === oldLower ? { ...e.addr, sheet: newName } : e.addr;
      const text = renameSheetInFormula(e.text, oldName, newName);
      if (text !== e.text) edits.push({ addr, formula: text, from: e.addr });
      next.push({ addr, text, dirty: this.dirty.has(e.key) });
    }
    this.reRegisterAll(next);
    return edits;
  }

  translate(formula: string, from: CellAddress, to: CellAddress): string {
    return translateFormulaBy(formula, to.row - from.row, to.col - from.col);
  }

  /** True when the formula cell is on a circular reference (it evaluates to 0). */
  isCircular(addr: CellAddress): boolean {
    return this.circular.has(cellKey(this.sidOf(addr.sheet), addr.row, addr.col));
  }

  /** Formula cells currently on a circular reference. */
  circularCells(): CellAddress[] {
    const out: CellAddress[] = [];
    for (const k of this.circular) {
      const e = this.formulas.get(k);
      if (e) out.push(e.addr);
    }
    return out;
  }

  /** Cells (formula or value) whose value the formula at addr reads directly (static references). */
  precedentsOf(addr: CellAddress): { cells: CellAddress[]; ranges: { sheet: string; r1: number; c1: number; r2: number; c2: number }[] } {
    const e = this.formulas.get(cellKey(this.sidOf(addr.sheet), addr.row, addr.col));
    if (!e) return { cells: [], ranges: [] };
    const names = this.sheetNameById();
    return {
      cells: e.cells.map((k) => {
        const d = decodeKey(k);
        return { sheet: names.get(d.sid) ?? '', row: d.row, col: d.col };
      }),
      ranges: e.ranges.map((r) => ({ sheet: names.get(r.sid) ?? '', r1: r.r1, c1: r.c1, r2: r.r2, c2: r.c2 })),
    };
  }

  /** Formula cells that directly reference addr. */
  dependentsOf(addr: CellAddress): CellAddress[] {
    const sid = this.sidOf(addr.sheet);
    const keys = new Set<number>();
    this.forEachCellDep(cellKey(sid, addr.row, addr.col), (d) => keys.add(d));
    this.ranges.forEachEntryContaining(sid, addr.row, addr.col, (e) => {
      for (const d of e.deps) keys.add(d);
    });
    const out: CellAddress[] = [];
    for (const k of keys) {
      const e = this.formulas.get(k);
      if (e) out.push(e.addr);
    }
    return out;
  }

  /** Number of formula cells known to the engine. */
  get formulaCount(): number {
    return this.formulas.size;
  }

  // ---- EvalEnv -----------------------------------------------------------------------------------------------

  readCell(sheet: string, row: number, col: number): Scalar {
    if (this.pending.size !== 0 || this.evaluating.size !== 0) {
      let sid = this.sheetExact.get(sheet);
      if (sid === undefined) sid = this.sidOf(sheet);
      const key = cellKey(sid, row, col);
      if (this.pending.has(key)) this.compute(key);
      else if (this.evaluating.has(key)) {
        // a cycle only visible at run time (INDIRECT/OFFSET): Excel reads 0
        this.circHit = true;
        return 0;
      }
    }
    return this.valueAt(sheet, row, col);
  }

  /** CellReader for the aggregate cache. */
  read(sheet: string, row: number, col: number): Scalar {
    return this.readCell(sheet, row, col);
  }

  rangeStats(sheet: string, r1: number, c1: number, r2: number, c2: number): RangeStats | null {
    return this.aggregates.stats(this.pass, sheet, r1, c1, r2, c2);
  }

  resolveSheet(name: string): string | null {
    const c = this.canonical.get(name.toLowerCase());
    if (c !== undefined) return c;
    this.refreshSheets();
    return this.canonical.get(name.toLowerCase()) ?? null;
  }

  nameNode(name: string): Node | null {
    const key = name.toUpperCase();
    let node = this.nameCache.get(key);
    if (node !== undefined) return node;
    const text = this.host.getDefinedName(name);
    node = text === null ? null : this.parseCached(stripEq(text));
    this.nameCache.set(key, node);
    return node;
  }

  parse(text: string): Node {
    return parseFormula(text);
  }

  // ---- internals ---------------------------------------------------------------------------------------------

  private parseCached(text: string): Node | null {
    let ast = this.parseCache.get(text);
    if (ast !== undefined) return ast;
    try {
      ast = parseFormula(text);
    } catch {
      ast = null;
    }
    if (this.parseCache.size >= PARSE_CACHE_LIMIT) this.parseCache.clear();
    this.parseCache.set(text, ast);
    return ast;
  }

  private refreshSheets(): void {
    const names = this.host.sheetNames();
    const sig = names.join('\u0000');
    if (sig === this.sheetSignature) return;
    this.sheetSignature = sig;
    this.canonical.clear();
    this.sheetExact.clear();
    for (const n of names) {
      this.canonical.set(n.toLowerCase(), n);
      this.sidOf(n);
    }
  }

  /** Stable numeric id for a sheet name (case-insensitive); unknown names get ids too. */
  private sidOf(sheet: string): number {
    const exact = this.sheetExact.get(sheet);
    if (exact !== undefined) return exact;
    const lower = sheet.toLowerCase();
    let id = this.sheetIds.get(lower);
    if (id === undefined) {
      id = this.nextSid++;
      this.sheetIds.set(lower, id);
    }
    this.sheetExact.set(sheet, id);
    return id;
  }

  private sheetNameById(): Map<number, string> {
    const out = new Map<number, string>();
    for (const [lower, id] of this.sheetIds) out.set(id, this.canonical.get(lower) ?? lower);
    return out;
  }

  private register(addr: CellAddress, formula: string): FormulaEntry {
    const sid = this.sidOf(addr.sheet);
    const key = cellKey(sid, addr.row, addr.col);
    const text = stripEq(formula);
    // formulas copied along a column/row share one template AST (memory: 3 ASTs instead of 300k)
    const tpl = templateText(text, addr.row, addr.col);
    const ast = this.parseCached(tpl ?? text);
    const dr = tpl !== null ? addr.row - BASE_ROW : 0;
    const dc = tpl !== null ? addr.col - BASE_COL : 0;
    const entry: FormulaEntry = { key, addr, sid, text, ast, cells: EMPTY, ranges: EMPTY_RANGES, volatile: false, names: false, dr, dc };
    if (ast) {
      const deps = collectDeps(ast, (s) => (s === null ? sid : this.sidOf(s)), (n) => this.nameNode(n), dr, dc);
      entry.cells = deps.cells;
      entry.volatile = deps.volatile;
      entry.names = deps.names;
      for (const c of deps.cells) {
        const cur = this.cellDeps.get(c);
        if (cur === undefined) this.cellDeps.set(c, key);
        else if (typeof cur === 'number') {
          if (cur !== key) this.cellDeps.set(c, new Set([cur, key]));
        } else cur.add(key);
      }
      const r = deps.ranges;
      if (r.length) {
        entry.ranges = [];
        for (let i = 0; i < r.length; i += 5) entry.ranges.push(this.ranges.acquire(r[i], r[i + 1], r[i + 2], r[i + 3], r[i + 4], key));
      }
    }
    if (entry.volatile) this.volatile.add(key);
    this.formulas.set(key, entry);
    return entry;
  }

  private unregister(e: FormulaEntry): void {
    for (const c of e.cells) {
      const cur = this.cellDeps.get(c);
      if (cur === undefined) continue;
      if (typeof cur === 'number') {
        if (cur === e.key) this.cellDeps.delete(c);
        continue;
      }
      cur.delete(e.key);
      if (cur.size === 1) this.cellDeps.set(c, cur.values().next().value as number);
      else if (cur.size === 0) this.cellDeps.delete(c);
    }
    for (const r of e.ranges) this.ranges.release(r, e.key);
    this.volatile.delete(e.key);
    this.formulas.delete(e.key);
  }

  private reRegisterAll(next: { addr: CellAddress; text: string; dirty: boolean }[]): void {
    this.formulas.clear();
    this.cellDeps.clear();
    this.ranges.clear();
    this.volatile.clear();
    this.circular.clear();
    this.dirty.clear();
    for (const n of next) {
      const e = this.register(n.addr, n.text);
      if (n.dirty) this.dirty.add(e.key);
    }
  }

  /**
   * Graph successors of a node: a cell key -> formulas referencing it directly + the range nodes containing
   * it; a range node (negative) -> formulas using the range + the next larger range of its family.
   */
  private neighbors(key: number): number[] {
    const out: number[] = [];
    if (key < 0) {
      const e = this.ranges.entryOfNode(key);
      if (!e) return out;
      for (const d of e.deps) out.push(d);
      const next = this.ranges.nextInFamily(e);
      if (next) out.push(next.node);
      return out;
    }
    this.forEachCellDep(key, (d) => out.push(d));
    const { sid, row, col } = decodeKey(key);
    this.ranges.forEachContaining(sid, row, col, (e) => out.push(e.node));
    return out;
  }

  private forEachCellDep(cell: number, fn: (formula: number) => void): void {
    const cur = this.cellDeps.get(cell);
    if (cur === undefined) return;
    if (typeof cur === 'number') fn(cur);
    else for (const d of cur) fn(d);
  }

  private recalcFrom(roots: Iterable<number>): CellAddress[] {
    return withDateSystem(this.host.date1904 === true, () => this.recalcRoots(roots));
  }

  private recalcRoots(roots: Iterable<number>): CellAddress[] {
    const all: number[] = [...roots];
    for (const k of this.volatile) all.push(k);
    for (const k of this.dirty) all.push(k);
    this.dirty.clear();
    const { order, cyclic } = topoOrder(all, (k) => this.neighbors(k));
    const changed: CellAddress[] = [];
    for (const k of order) {
      if (!this.formulas.has(k)) continue;
      if (cyclic.has(k)) this.circular.add(k);
      else this.circular.delete(k);
      this.pending.add(k);
    }
    this.changed = changed;
    try {
      for (const k of order) if (this.pending.has(k)) this.compute(k);
    } finally {
      this.pending.clear();
      this.evaluating.clear();
      this.changed = null;
    }
    return changed;
  }

  /** Evaluate one pending formula and store its value. */
  private compute(key: number): void {
    this.pending.delete(key);
    const e = this.formulas.get(key);
    if (!e) return;
    let value: Scalar;
    if (this.circular.has(key)) value = 0;
    else if (!e.ast) value = ERR.NAME;
    else {
      this.evaluating.add(key);
      try {
        value = new EvalContext(this, e.addr.sheet, e.addr.row, e.addr.col).withOrigin(e.dr, e.dc).evaluateTop(e.ast);
      } catch (err) {
        value = err instanceof RangeError ? ERR.CALC : ERR.VALUE;
      } finally {
        this.evaluating.delete(key);
      }
    }
    const old = this.valueAt(e.addr.sheet, e.addr.row, e.addr.col);
    if (!sameScalar(old, value)) this.changed?.push(e.addr);
    this.host.setComputed(e.addr, value);
  }
}

function stripEq(f: string): string {
  return f.charCodeAt(0) === 61 ? f.slice(1) : f;
}
