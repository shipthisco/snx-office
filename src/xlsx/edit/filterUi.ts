/**
 * AutoFilter drop-down buttons on the header row of the filter range, and the filter panel (sort,
 * searchable value checklist, condition). Buttons are a small pool of DOM elements repositioned on
 * each rendered frame (only the visible columns of the range).
 */
import { h } from '../../core/dom';
import type { SheetView } from '../view/sheetView';
import { distinctValues, filterState, type CondOp, type ColumnFilter, type SortFilterOps } from './sortFilter';
import { place } from './menu';

type T = (s: string) => string;

const MAX_LIST = 1000;

export class FilterUi {
  private pool: HTMLButtonElement[] = [];
  private panel: HTMLElement | null = null;
  private lastKey = '';

  constructor(private view: SheetView, private host: () => HTMLElement, private t: T, private sf: SortFilterOps, private date1904: () => boolean, private canEdit: () => boolean) {
    view.events.on('frame', () => this.position());
  }

  /** Reposition the buttons (cheap; called per frame). */
  position(): void {
    const sheet = this.view.sheet;
    const st = sheet ? filterState(sheet) : null;
    const g = this.view.geometry;
    if (!st || !g) {
      this.hideFrom(0);
      this.lastKey = '';
      return;
    }
    const { r1, c1, c2 } = st.range;
    const vis = this.view.visibleRange();
    const frozenRow = r1 < sheet.view.frozenRows;
    if (!frozenRow && (r1 < vis.r1 || r1 > vis.r2)) {
      this.hideFrom(0);
      return;
    }
    const fc = sheet.view.frozenCols;
    const cols: number[] = [];
    for (let c = Math.max(c1, 0); c <= c2 && cols.length < 200; c++) {
      if (c >= fc && (c < vis.c1 || c > vis.c2)) continue;
      if (this.view.cols.size(c) <= 0) continue;
      cols.push(c);
    }
    const key = `${g.sx},${g.sy},${g.scale},${cols.join(',')},${[...st.cols.keys()].join(',')},${this.view.rows.size(r1)}`;
    if (key === this.lastKey) return;
    this.lastKey = key;
    cols.forEach((c, i) => {
      let b = this.pool[i];
      if (!b) {
        b = h('button', { type: 'button', class: 'snx-xlsx-filterbtn', 'data-testid': 'xlsx-filter-btn', 'aria-label': this.t('Filter') });
        b.addEventListener('pointerdown', (e) => {
          e.stopPropagation();
          e.preventDefault();
        });
        b.addEventListener('click', () => this.open(+b!.dataset['col']!, b!));
        this.view.layer.append(b);
        this.pool.push(b);
      }
      const rc = this.view.cellRect(r1, c);
      const size = Math.min(18, Math.max(12, rc.h - 4));
      b.style.display = '';
      b.style.width = b.style.height = size + 'px';
      b.style.left = rc.x + rc.w - size - 2 + 'px';
      b.style.top = rc.y + rc.h - size - 2 + 'px';
      b.dataset['col'] = String(c);
      const active = st.cols.has(c);
      b.classList.toggle('active', active);
      b.textContent = active ? '⏷' : '▾';
      b.title = this.t(active ? 'Filtered' : 'Filter');
    });
    this.hideFrom(cols.length);
  }

  private hideFrom(i: number): void {
    for (let k = i; k < this.pool.length; k++) this.pool[k]!.style.display = 'none';
  }

  invalidate(): void {
    this.lastKey = '';
    this.position();
  }

  close(): void {
    if (!this.panel) return;
    const hadFocus = this.panel.contains(this.panel.ownerDocument.activeElement);
    this.panel.remove();
    this.panel = null;
    if (hadFocus) this.view.focus();
  }

  /** Open the filter panel for column `col`. */
  open(col: number, anchor?: HTMLElement): void {
    this.close();
    const sheet = this.view.sheet;
    const st = filterState(sheet);
    if (!st) return;
    const t = this.t;
    const cur = st.cols.get(col);
    const values = distinctValues(sheet, col, st.range.r1 + 1, st.range.r2, this.date1904());
    const checks: { text: string; box: HTMLInputElement; row: HTMLElement }[] = [];
    const list = h('div', { class: 'snx-xlsx-filter-list', 'data-testid': 'xlsx-filter-list' });
    const all = h('input', { type: 'checkbox', 'data-testid': 'xlsx-filter-all' });
    all.checked = !cur?.values;
    list.append(h('label', { class: 'snx-xlsx-filter-item' }, all, ' ', t('(Select all)')));
    values.slice(0, MAX_LIST).forEach((v) => {
      const box = h('input', { type: 'checkbox' });
      box.checked = !cur?.values || cur.values.has(v.text);
      const row = h('label', { class: 'snx-xlsx-filter-item', 'data-testid': 'xlsx-filter-value', 'data-value': v.text }, box, ' ', v.text === '' ? t('(Blanks)') : v.text, h('span', { class: 'snx-xlsx-filter-count' }, String(v.count)));
      checks.push({ text: v.text, box, row });
      list.append(row);
    });
    if (values.length > MAX_LIST) list.append(h('div', { class: 'snx-xlsx-filter-more' }, t('Not all items are shown. Use search to narrow the list.')));
    all.addEventListener('change', () => {
      for (const c of checks) if (c.row.style.display !== 'none') c.box.checked = all.checked;
    });
    const search = h('input', { type: 'search', class: 'snx-xlsx-input', placeholder: t('Search'), 'data-testid': 'xlsx-filter-search' });
    search.addEventListener('input', () => {
      const q = search.value.toLowerCase();
      for (const c of checks) {
        const show = !q || c.text.toLowerCase().includes(q);
        c.row.style.display = show ? '' : 'none';
        if (q) c.box.checked = show;
      }
    });
    const ops: [CondOp | '', string][] = [['', 'No condition'], ['eq', 'Equals'], ['ne', 'Does not equal'], ['gt', 'Greater than'], ['ge', 'Greater than or equal to'], ['lt', 'Less than'], ['le', 'Less than or equal to'], ['begins', 'Begins with'], ['ends', 'Ends with'], ['contains', 'Contains'], ['notContains', 'Does not contain']];
    const op = h('select', { class: 'snx-tb-select', 'data-testid': 'xlsx-filter-op', 'aria-label': t('Condition') }, ...ops.map(([v, l]) => h('option', { value: v }, t(l))));
    const val = h('input', { type: 'text', class: 'snx-xlsx-input', 'data-testid': 'xlsx-filter-val', 'aria-label': t('Value') });
    if (cur?.conds?.[0]) {
      op.value = cur.conds[0].op;
      val.value = cur.conds[0].val;
    }
    const btn = (label: string, testid: string, run: () => void, primary = false): HTMLButtonElement => {
      const b = h('button', { type: 'button', class: 'snx-xlsx-btn' + (primary ? ' primary' : ''), 'data-testid': testid }, t(label));
      b.addEventListener('click', run);
      return b;
    };
    const sortBtn = (asc: boolean): HTMLButtonElement => btn(asc ? 'Sort A to Z' : 'Sort Z to A', asc ? 'xlsx-filter-sort-asc' : 'xlsx-filter-sort-desc', () => {
      this.close();
      this.sf.sort(st.range, [{ col, asc }], true);
    });
    const apply = (): void => {
      let f: ColumnFilter | null = null;
      if (op.value) f = { conds: [{ op: op.value as CondOp, val: val.value }] };
      else if (checks.some((c) => !c.box.checked) && checks.length) {
        const set = new Set(checks.filter((c) => c.box.checked).map((c) => c.text));
        // Values beyond the shown list stay selected.
        for (const v of values.slice(MAX_LIST)) set.add(v.text);
        f = { values: set };
      }
      this.close();
      this.sf.setColumnFilter(col, f);
    };
    const panel = h('div', { class: 'snx-xlsx-menu snx-xlsx-filter', 'data-testid': 'xlsx-filter-panel' },
      h('div', { class: 'snx-xlsx-filter-sorts' }, sortBtn(true), sortBtn(false)),
      search, list,
      h('div', { class: 'snx-xlsx-filter-cond' }, op, val),
      h('div', { class: 'snx-xlsx-dialog-buttons' },
        btn('Clear filter', 'xlsx-filter-clear', () => {
          this.close();
          this.sf.setColumnFilter(col, null);
        }),
        btn('Cancel', 'xlsx-filter-cancel', () => this.close()),
        btn('OK', 'xlsx-filter-ok', apply, true)));
    if (!this.canEdit()) for (const b of Array.from(panel.querySelectorAll('button'))) if (b.dataset['testid'] !== 'xlsx-filter-cancel') b.disabled = true;
    panel.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') this.close();
      else if (e.key === 'Enter') apply();
    });
    panel.addEventListener('pointerdown', (e) => e.stopPropagation());
    const host = this.host();
    host.append(panel);
    this.panel = panel;
    const r = (anchor ?? this.view.el).getBoundingClientRect();
    place(host, panel, r.left, r.bottom + 2);
    search.focus();
    const onDoc = (e: Event): void => {
      if (!panel.isConnected) document.removeEventListener('pointerdown', onDoc, true);
      else if (!panel.contains(e.target as Node)) {
        this.close();
        document.removeEventListener('pointerdown', onDoc, true);
      }
    };
    setTimeout(() => document.addEventListener('pointerdown', onDoc, true), 0);
  }
}
