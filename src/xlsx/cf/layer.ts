/**
 * Conditional formatting wiring: one CfFormatter per sheet installed as the grid's cell decorator, a
 * graph-less formula engine for rule formulas, and undoable rule edits used by the dialog.
 */
import { FormulaEngine } from '../../formula/engine';
import type { ConditionalFormat, Dxf, Range, Sheet, Workbook } from '../model';
import type { SheetView } from '../view/sheetView';
import type { Ops } from '../edit/ops';
import { CfFormatter, type CfEvaluator } from './rules';

export class CfLayer {
  private formatters = new WeakMap<Sheet, CfFormatter>();
  private engine: FormulaEngine | null = null;
  private engineFor: Workbook | null = null;

  constructor(private view: SheetView, private wb: () => Workbook) {}

  private readonly evaluate: CfEvaluator = (formula, sheet, row, col) => {
    const wb = this.wb();
    if (!this.engine || this.engineFor !== wb) {
      // No dependency graph: evaluate() only reads current model values.
      this.engine = new FormulaEngine(wb);
      this.engineFor = wb;
    }
    const v = this.engine.evaluate(formula, { sheet, row, col });
    return Array.isArray(v) ? (v[0]?.[0] ?? null) : v;
  };

  /** The visible sheet changed (or was reloaded): install its decorator. */
  sheetShown(): void {
    const sheet = this.view.sheet;
    if (!sheet) return;
    if (!sheet.conditionalFormats.length) {
      this.view.decorate = null;
      return;
    }
    let f = this.formatters.get(sheet);
    if (!f) {
      f = new CfFormatter(sheet, this.wb().styles, this.evaluate);
      this.formatters.set(sheet, f);
    }
    this.view.decorate = f.decorate;
  }

  /** Workbook replaced. */
  reset(): void {
    this.formatters = new WeakMap();
    this.engine = null;
    this.engineFor = null;
  }

  /** Formula results changed: memoised rule results are stale (the grid repaints the viewport). */
  invalidate(): void {
    const s = this.view.sheet;
    const f = s ? this.formatters.get(s) : undefined;
    if (f) {
      f.invalidate();
      this.view.requestRender(true);
    }
  }

  formatterFor(sheet: Sheet): CfFormatter | undefined {
    return this.formatters.get(sheet);
  }

  // ----- edits -------------------------------------------------------------------------------------

  /** Replace the sheet's rule list in one undoable step. */
  setRules(ops: Ops, sheet: Sheet, next: ConditionalFormat[], label: string): void {
    const extra = {
      save: () => sheet.conditionalFormats,
      load: (s: unknown) => {
        sheet.conditionalFormats = s as ConditionalFormat[];
        this.sheetShown();
      },
    };
    ops.region(sheet, [], { label, values: false, layout: true, extra: [extra] }, () => {
      sheet.conditionalFormats = next;
    });
    this.sheetShown();
  }

  /** Add a rule over `ranges` at top priority. */
  addRule(ops: Ops, sheet: Sheet, ranges: Range[], rule: Omit<ConditionalFormat['rules'][number], 'priority'>, dxf?: Dxf): void {
    const styles = this.wb().styles;
    const dxfId = dxf ? styles.addDxf(dxf) : undefined;
    // New rule first; existing priorities shift down by one.
    const shifted = sheet.conditionalFormats.map((cf) => ({ ...cf, rules: cf.rules.map((r) => ({ ...r, priority: r.priority + 1, raw: r.raw })) }));
    const cf: ConditionalFormat = { ranges, rules: [{ ...rule, priority: 1, ...(dxfId !== undefined ? { dxfId } : {}) }] };
    this.setRules(ops, sheet, [cf, ...shifted], 'Conditional formatting');
  }

  /** Remove rules intersecting `ranges` (null = the whole sheet). */
  clearRules(ops: Ops, sheet: Sheet, ranges: Range[] | null): void {
    if (!sheet.conditionalFormats.length) return;
    const next = ranges
      ? sheet.conditionalFormats.filter((cf) => !cf.ranges.some((a) => ranges.some((b) => a.r1 <= b.r2 && b.r1 <= a.r2 && a.c1 <= b.c2 && b.c1 <= a.c2)))
      : [];
    if (next.length !== sheet.conditionalFormats.length) this.setRules(ops, sheet, next, 'Clear rules');
  }

  removeRuleAt(ops: Ops, sheet: Sheet, cfIndex: number, ruleIndex: number): void {
    const next = sheet.conditionalFormats
      .map((cf, i) => (i === cfIndex ? { ...cf, rules: cf.rules.filter((_, j) => j !== ruleIndex) } : cf))
      .filter((cf) => cf.rules.length > 0);
    this.setRules(ops, sheet, next, 'Delete rule');
  }
}
