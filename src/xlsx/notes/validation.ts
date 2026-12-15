/**
 * Data-validation drop-down lists: when the active cell has a list validation, a small arrow button sits at
 * its right edge; clicking it (or Alt+Down) shows the allowed values and picking one enters it. List
 * sources may be literal ("a,b,c"), a range, another sheet's range or a defined name.
 */
import { h } from '../../core/dom';
import { FormulaEngine } from '../../formula/engine';
import { FormulaError } from '../../formula/types';
import type { DataValidation, Workbook } from '../model';
import type { SheetView } from '../view/sheetView';
import { popupMenu, type MenuEntry } from '../edit/menu';

type T = (s: string) => string;

const MAX_ITEMS = 1000;

/** The list validation covering (row, col), if any. */
export function listValidationAt(dvs: DataValidation[], row: number, col: number): DataValidation | undefined {
  for (const dv of dvs) {
    if (dv.type !== 'list' || dv.showDropDown) continue; // showDropDown="1" means "hide the arrow" in OOXML
    for (const r of dv.ranges) if (row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2) return dv;
  }
  return undefined;
}

/** Allowed values of a list validation. */
export function listItems(dv: DataValidation, evaluate: (f: string) => unknown): string[] {
  const f = (dv.formula1 ?? '').trim();
  if (!f) return [];
  if (f.startsWith('"')) {
    return f.slice(1, f.endsWith('"') ? -1 : undefined).replace(/""/g, '"').split(',').map((s) => s.trim()).filter((s) => s !== '');
  }
  const v = evaluate(f);
  const out: string[] = [];
  const push = (x: unknown): void => {
    if (out.length >= MAX_ITEMS || x === null || x === undefined || x instanceof FormulaError) return;
    const s = typeof x === 'boolean' ? (x ? 'TRUE' : 'FALSE') : String(x);
    if (s !== '') out.push(s);
  };
  if (Array.isArray(v)) for (const row of v) for (const x of row as unknown[]) push(x);
  else push(v);
  return out;
}

export class ValidationUi {
  private btn: HTMLButtonElement;
  private engine: FormulaEngine | null = null;
  private engineFor: Workbook | null = null;
  private current: { row: number; col: number; dv: DataValidation } | null = null;
  private off: (() => void)[] = [];

  constructor(
    private view: SheetView, private wb: () => Workbook, private host: () => HTMLElement, private t: T,
    private canEdit: () => boolean, private enter: (row: number, col: number, text: string) => void,
  ) {
    this.btn = h('button', { type: 'button', class: 'snx-xlsx-dvbtn', 'data-testid': 'xlsx-dv-button', 'aria-label': t('Choose a value'), title: t('Choose a value') }, '▾');
    this.btn.style.display = 'none';
    this.btn.addEventListener('pointerdown', (e) => {
      e.stopPropagation();
      e.preventDefault();
    });
    this.btn.addEventListener('click', () => this.open());
    view.layer.append(this.btn);
    this.off.push(view.events.on('frame', () => this.position()));
    this.off.push(view.addKeyHandler((e) => {
      if (e.altKey && e.key === 'ArrowDown' && this.current) {
        e.preventDefault();
        this.open();
        return true;
      }
      return false;
    }));
  }

  destroy(): void {
    for (const o of this.off) o();
    this.btn.remove();
  }

  reset(): void {
    this.engine = null;
    this.engineFor = null;
  }

  private evaluate = (formula: string): unknown => {
    const wb = this.wb();
    if (!this.engine || this.engineFor !== wb) {
      this.engine = new FormulaEngine(wb);
      this.engineFor = wb;
    }
    const a = this.view.selection.active;
    return this.engine.evaluate(formula, { sheet: this.view.sheet.name, row: a.row, col: a.col });
  };

  /** Show the arrow next to the active cell when it has a list validation (called per frame; O(#validations)). */
  position(): void {
    const sheet = this.view.sheet;
    const a = this.view.selection.active;
    const dv = sheet && this.canEdit() && sheet.dataValidations.length ? listValidationAt(sheet.dataValidations, a.row, a.col) : undefined;
    if (!dv) {
      this.current = null;
      this.btn.style.display = 'none';
      return;
    }
    this.current = { row: a.row, col: a.col, dv };
    const rc = this.view.cellRect(a.row, a.col);
    const g = this.view.geometry;
    if (!g || rc.y + rc.h <= g.hdrH / g.dpr || rc.x + rc.w <= g.hdrW / g.dpr) {
      this.btn.style.display = 'none';
      return;
    }
    const size = Math.max(14, Math.min(20, rc.h));
    const st = this.btn.style;
    st.display = '';
    st.width = st.height = size + 'px';
    st.left = rc.x + rc.w + 1 + 'px';
    st.top = rc.y + rc.h - size + 'px';
  }

  /** Open the value list for the active cell. Returns false when it has no list validation. */
  open(): boolean {
    const cur = this.current;
    if (!cur || !this.canEdit()) return false;
    const items = listItems(cur.dv, this.evaluate);
    const r = this.btn.getBoundingClientRect();
    const rc = this.view.cellRect(cur.row, cur.col);
    const grid = this.view.el.getBoundingClientRect();
    const entries: MenuEntry[] = items.length
      ? items.map((text, i) => ({ id: 'dv' + i, label: text, run: () => this.enter(cur.row, cur.col, text) }))
      : [{ id: 'none', label: 'No values', disabled: true, run: () => undefined }];
    popupMenu(this.host(), grid.left + rc.x, r.bottom + 1, entries, (s) => (items.includes(s) ? s : this.t(s)), 'xlsx-dv-menu');
    return true;
  }
}
