/**
 * The single integration point between the spreadsheet editor and the formula engine (src/formula).
 *
 * - After load the dependency graph is built off the critical path (first paint shows the cached
 *   values from the file). Files that need it (fullCalcOnLoad, formulas without a cached value) are
 *   calculated right after the first frame; others when the browser is idle.
 * - Any edit before that builds the graph synchronously, so results are always correct.
 * - Edits report the cells they touched; only their dependents are recalculated (incremental), and
 *   the changed formula cells are reported back so the view invalidates just those.
 */
import { FormulaEngine, type FormulaEdit } from '../../formula/engine';
import type { CellAddress, Scalar } from '../../formula/types';
import { T_BLANK, type Sheet, type Workbook } from '../model';

export type ChangedFn = (cells: CellAddress[]) => void;

/** Batches larger than this rebuild the dependency graph instead of updating it cell by cell. */
const BATCH_REBUILD = 20000;

export class CalcBridge {
  private engine: FormulaEngine | null = null;
  private timer: ReturnType<typeof setTimeout> | 0 = 0;
  private idle = 0;
  /** Set while a batch is open: cells are collected and recalculated once at the end. */
  private batch: { sheet: string; row: number; col: number }[] | null = null;

  constructor(private wb: () => Workbook, private onChanged: ChangedFn) {}

  get built(): boolean {
    return this.engine !== null;
  }

  /** Forget the graph (new workbook loaded) and schedule a background build. */
  reset(): void {
    this.cancel();
    this.engine = null;
    const wb = this.wb();
    const urgent = wb.fullCalcOnLoad || needsCalc(wb);
    if (urgent) {
      this.timer = setTimeout(() => {
        this.timer = 0;
        this.build();
      }, 0);
    } else if (typeof requestIdleCallback === 'function') {
      this.idle = requestIdleCallback(() => {
        this.idle = 0;
        this.build();
      }, { timeout: 3000 });
    } else {
      this.timer = setTimeout(() => {
        this.timer = 0;
        this.build();
      }, 200);
    }
  }

  cancel(): void {
    if (this.timer) clearTimeout(this.timer);
    if (this.idle && typeof cancelIdleCallback === 'function') cancelIdleCallback(this.idle);
    this.timer = 0;
    this.idle = 0;
  }

  /**
   * Build the dependency graph. The first build after load keeps the cached values from the file (like
   * Excel) unless the file asks for fullCalcOnLoad: only formulas without a cached value, their dependents
   * and volatile cells are computed. `full` recomputes everything (after bulk edits made while the graph
   * was dropped). Reports the cells whose value changed.
   */
  build(full = false): FormulaEngine {
    this.cancel();
    if (this.engine) return this.engine;
    const wb = this.wb();
    const engine = new FormulaEngine(wb);
    this.engine = engine;
    const changed = engine.rebuild({ trustCached: !full && !wb.fullCalcOnLoad });
    if (changed.length) this.onChanged(changed);
    return engine;
  }

  /** The engine, built on demand. */
  ensure(): FormulaEngine {
    return this.engine ?? this.build();
  }

  /** Group many cellChanged() calls (paste, fill, sort): recalc runs once in end(). */
  begin(): void {
    if (!this.batch) this.batch = [];
  }

  end(): void {
    const b = this.batch;
    this.batch = null;
    if (!b || !b.length) return;
    this.flush(b);
  }

  /** A cell's value or formula changed in the model. */
  cellChanged(sheet: Sheet, row: number, col: number): void {
    const addr = { sheet: sheet.name, row, col };
    if (this.batch) this.batch.push(addr);
    else this.flush([addr]);
  }

  private flush(cells: CellAddress[]): void {
    // The engine has no batch setCell: past this size one rebuild (linear in the formula count)
    // beats per-cell graph updates with a recalc each (sort/paste/fill of 100k+ cells).
    if (cells.length > BATCH_REBUILD) {
      // the graph may not exist yet (edit before the idle build): values are stale either way
      this.engine = null;
      this.build(true);
      return;
    }
    const engine = this.ensure();
    const out: CellAddress[] = [];
    const seen = new Map<string, Set<number>>();
    for (const a of cells) {
      let set = seen.get(a.sheet);
      if (!set) seen.set(a.sheet, (set = new Set()));
      const key = a.row * 16384 + a.col;
      if (set.has(key)) continue;
      set.add(key);
      for (const c of engine.setCell(a)) out.push(c);
    }
    if (out.length) this.onChanged(out);
  }

  /** Rewrite formula references for an insert/delete; returns edits to apply to the model (then call recalc()). */
  shift(sheet: Sheet, axis: 'row' | 'col', at: number, count: number): FormulaEdit[] {
    return this.ensure().shift(sheet.name, axis, at, count);
  }

  renameSheet(oldName: string, newName: string): FormulaEdit[] {
    return this.ensure().renameSheet(oldName, newName);
  }

  /** Defined names changed: re-resolve and recalculate the formulas that use names. */
  namesChanged(): void {
    if (!this.engine) return;
    const out = this.engine.namesChanged();
    if (out.length) this.onChanged(out);
  }

  /** Recalculate formulas made dirty by shift()/renameSheet(). */
  recalc(): void {
    if (!this.engine) return;
    const out = this.engine.recalc();
    if (out.length) this.onChanged(out);
  }

  /** Sheets were added/removed/reordered: rebuild the graph (rare, structural). */
  sheetsChanged(): void {
    if (!this.engine) return;
    this.engine = null;
    this.build(true);
  }

  /** The formula cell is on a circular reference (computed as 0, like Excel). */
  isCircular(sheet: string, row: number, col: number): boolean {
    return this.engine?.isCircular({ sheet, row, col }) ?? false;
  }

  /** One-off evaluation (formula bar preview, conditional formats). */
  evaluate(formula: string, at: CellAddress): Scalar | Scalar[][] {
    return this.ensure().evaluate(formula, at);
  }

  translate(formula: string, dr: number, dc: number): string {
    return this.ensure().translate(formula, { sheet: '', row: 0, col: 0 }, { sheet: '', row: dr, col: dc });
  }
}

/** True when some loaded formula cell has no cached value (the file was written without values). */
function needsCalc(wb: Workbook): boolean {
  for (const s of wb.sheets) {
    if (!s.loaded || !hasFormulas(s)) continue;
    let missing = false;
    s.cells.forEachRowMajor((_r, _c, b, i) => {
      if (!missing && b.f && b.f[i] && b.t[i] === T_BLANK) missing = true;
    });
    if (missing) return true;
  }
  return false;
}

function hasFormulas(s: Sheet): boolean {
  return s.formulas.length > 0 || s.sharedGroups.length > 0;
}
