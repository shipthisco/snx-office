/**
 * DOM chrome around the grid: formula bar (name box + fx input), sheet tabs, status bar.
 * Plain DOM, no framework; every interactive element carries a data-testid.
 */
import { h } from '../../core/dom';
import type { Sheet, Workbook } from '../model';
import { formatValue } from '../../formula/numfmt';
import type { SelectionStats } from './stats';

type T = (s: string) => string;

export class FormulaBar {
  readonly el: HTMLDivElement;
  readonly nameBox: HTMLInputElement;
  readonly input: HTMLTextAreaElement;
  /** Called with the name-box text on Enter; return false when it is not a valid address/name. */
  onNavigate: ((text: string) => boolean) | null = null;
  /** Set by the editing layer to make the formula input editable; called on Enter. */
  onCommit: ((text: string) => void) | null = null;
  /** Called when the user starts typing in the formula input (editing layer hook). */
  onInput: ((text: string) => void) | null = null;
  /** Escape in the formula input (editing layer hook). */
  onCancel: (() => void) | null = null;
  private shown = '';

  constructor(t: T) {
    this.nameBox = h('input', {
      class: 'snx-xlsx-namebox', type: 'text', spellcheck: false, 'aria-label': t('Name box'),
      'data-testid': 'xlsx-namebox',
    });
    this.input = h('textarea', {
      class: 'snx-xlsx-formula', rows: 1, spellcheck: false, 'aria-label': t('Formula bar'),
      'data-testid': 'xlsx-formula-input',
    });
    this.input.readOnly = true;
    this.el = h('div', { class: 'snx-xlsx-fbar' },
      this.nameBox,
      h('span', { class: 'snx-xlsx-fx', 'aria-hidden': 'true' }, 'fx'),
      this.input);
    this.nameBox.addEventListener('focus', () => this.nameBox.select());
    this.nameBox.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        const ok = this.onNavigate?.(this.nameBox.value.trim()) ?? false;
        if (!ok) {
          this.nameBox.classList.add('snx-xlsx-invalid');
          setTimeout(() => this.nameBox.classList.remove('snx-xlsx-invalid'), 600);
        }
      } else if (e.key === 'Escape') {
        this.nameBox.blur();
      }
    });
    this.input.addEventListener('keydown', (e) => {
      if (this.input.readOnly) return;
      if (e.key === 'Enter' && !e.altKey) {
        e.preventDefault();
        this.onCommit?.(this.input.value);
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.input.value = this.shown;
        this.onCancel?.();
      }
    });
    this.input.addEventListener('input', () => this.onInput?.(this.input.value));
  }

  setEditable(on: boolean): void {
    this.input.readOnly = !on || !this.onCommit;
  }

  show(address: string, content: string): void {
    if (document.activeElement !== this.nameBox) this.nameBox.value = address;
    this.shown = content;
    if (document.activeElement !== this.input) this.input.value = content;
  }
}

export class SheetTabs {
  readonly el: HTMLDivElement;
  private list: HTMLDivElement;
  onSelect: ((index: number) => void) | null = null;
  /** Extra buttons (add sheet...) can be appended here by the editing layer. */
  readonly actions: HTMLDivElement;

  constructor(t: T) {
    this.list = h('div', { class: 'snx-xlsx-tablist', role: 'tablist', 'aria-label': t('Sheets') });
    this.actions = h('div', { class: 'snx-xlsx-tabactions' });
    this.el = h('div', { class: 'snx-xlsx-tabs', 'data-testid': 'xlsx-sheet-tabs' }, this.actions, this.list);
  }

  private sig = '';

  render(wb: Workbook, active: number): void {
    // Same sheets as last time: only move the active marker, so the clicked button survives
    // (a double-click to rename needs both clicks on the same element).
    const sig = wb.sheets.map((s) => s.state + ':' + s.name + ':' + (s.tabColor ? JSON.stringify(s.tabColor) : '')).join('\u0000');
    if (sig === this.sig) {
      for (const b of Array.from(this.list.children) as HTMLElement[]) {
        const on = +b.dataset['index']! === active;
        b.classList.toggle('active', on);
        b.setAttribute('aria-selected', String(on));
      }
      this.scrollActive();
      return;
    }
    this.sig = sig;
    const items: HTMLElement[] = [];
    wb.sheets.forEach((s: Sheet, i: number) => {
      if (s.state !== 'visible') return;
      const color = s.tabColor ? wb.styles.colors.css(s.tabColor, null) : null;
      const b = h('button', {
        type: 'button', class: 'snx-xlsx-tab' + (i === active ? ' active' : ''), role: 'tab',
        'aria-selected': String(i === active), 'data-testid': 'xlsx-sheet-tab', 'data-sheet': s.name, 'data-index': String(i),
        title: s.name,
      }, s.name);
      if (color) b.style.setProperty('--snx-xlsx-tab-color', color);
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', () => this.onSelect?.(i));
      items.push(b);
    });
    this.list.replaceChildren(...items);
    this.scrollActive();
  }

  private scrollActive(): void {
    // Keep the active tab visible without scrollIntoView (which would also scroll the host).
    const act = this.list.querySelector<HTMLElement>('.active');
    if (act) {
      const l = act.offsetLeft;
      const r = l + act.offsetWidth;
      if (l < this.list.scrollLeft) this.list.scrollLeft = l;
      else if (r > this.list.scrollLeft + this.list.clientWidth) this.list.scrollLeft = r - this.list.clientWidth;
    }
  }
}

const ZOOMS = [0.5, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 2, 3, 4];

export class StatusBar {
  readonly el: HTMLDivElement;
  private info: HTMLSpanElement;
  private avg: HTMLSpanElement;
  private count: HTMLSpanElement;
  private sum: HTMLSpanElement;
  private zoomSel: HTMLSelectElement;
  onZoom: ((z: number) => void) | null = null;

  constructor(private t: T) {
    this.info = h('span', { class: 'snx-xlsx-info', 'data-testid': 'xlsx-status-info' });
    this.avg = h('span', { class: 'snx-xlsx-stat', 'data-testid': 'xlsx-stat-average' });
    this.count = h('span', { class: 'snx-xlsx-stat', 'data-testid': 'xlsx-stat-count' });
    this.sum = h('span', { class: 'snx-xlsx-stat', 'data-testid': 'xlsx-stat-sum' });
    this.zoomSel = h('select', { class: 'snx-xlsx-zoomsel', 'aria-label': t('Zoom'), 'data-testid': 'xlsx-zoom' });
    for (const z of ZOOMS) this.zoomSel.append(h('option', { value: String(z) }, `${Math.round(z * 100)}%`));
    this.zoomSel.addEventListener('change', () => this.onZoom?.(+this.zoomSel.value));
    const out = h('button', { type: 'button', class: 'snx-xlsx-zbtn', title: t('Zoom out'), 'aria-label': t('Zoom out'), 'data-testid': 'xlsx-zoom-out' }, '−');
    const inn = h('button', { type: 'button', class: 'snx-xlsx-zbtn', title: t('Zoom in'), 'aria-label': t('Zoom in'), 'data-testid': 'xlsx-zoom-in' }, '+');
    out.addEventListener('click', () => this.onZoom?.(this.step(-1)));
    inn.addEventListener('click', () => this.onZoom?.(this.step(1)));
    this.el = h('div', { class: 'snx-statusbar snx-xlsx-status', 'data-testid': 'xlsx-status' },
      this.info, h('span', { class: 'spacer' }), this.avg, this.count, this.sum, out, this.zoomSel, inn);
  }

  private current = 1;
  private step(dir: 1 | -1): number {
    const z = this.current;
    if (dir > 0) return ZOOMS.find((x) => x > z + 1e-6) ?? ZOOMS[ZOOMS.length - 1]!;
    return [...ZOOMS].reverse().find((x) => x < z - 1e-6) ?? ZOOMS[0]!;
  }

  setZoom(z: number): void {
    this.current = z;
    let opt = [...this.zoomSel.options].find((o) => Math.abs(+o.value - z) < 1e-6);
    if (!opt) {
      opt = h('option', { value: String(z) }, `${Math.round(z * 100)}%`);
      this.zoomSel.append(opt);
    }
    this.zoomSel.value = opt.value;
  }

  setInfo(text: string): void {
    this.info.textContent = text;
  }

  /** Show stats; pass null to hide (single cell selected), 'pending' while computing. */
  setStats(s: SelectionStats | null | 'pending', numFmt = 'General'): void {
    if (s === null) {
      this.avg.textContent = this.count.textContent = this.sum.textContent = '';
      return;
    }
    if (s === 'pending') {
      this.avg.textContent = '';
      this.sum.textContent = '';
      this.count.textContent = this.t('Calculating…');
      return;
    }
    const fmt = (v: number): string => formatValue(v, numFmt).text;
    this.count.textContent = s.count > 0 ? `${this.t('Count')}: ${s.count.toLocaleString()}` : '';
    this.avg.textContent = s.numCount > 0 ? `${this.t('Average')}: ${fmt(s.average)}` : '';
    this.sum.textContent = s.numCount > 0 ? `${this.t('Sum')}: ${fmt(s.sum)}` : '';
  }
}
