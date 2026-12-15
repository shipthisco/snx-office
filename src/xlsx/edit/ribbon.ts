/**
 * Formatting toolbar: font, size, B/I/U/S, colours, borders, alignment, wrap, merge, number formats,
 * decimals, clear formatting, format painter, insert/delete, sort, filter, find. Reflects the active
 * cell's format on every selection change (a handful of DOM writes, no scans).
 */
import { h } from '../../core/dom';
import type { Toolbar } from '../../core/toolbar';
import type { BorderStyle } from '../model';
import { NUMBER_FORMATS, BORDER_PRESETS, COMMA_STYLE, presetFor, type BorderPreset } from './formats';
import { closeMenus, menuButton, popupMenu, type MenuEntry } from './menu';

type T = (s: string) => string;

/** Commands the ribbon runs (implemented by the controller). */
export interface RibbonActions {
  host(): HTMLElement;
  undo(): void;
  redo(): void;
  painter(sticky: boolean): void;
  clearFormats(): void;
  font(patch: { name?: string; sz?: number; b?: boolean; i?: boolean; u?: boolean; strike?: boolean; color?: string | null }): void;
  fill(color: string | null): void;
  borders(preset: BorderPreset, style: BorderStyle, color: string): void;
  align(h: 'left' | 'center' | 'right' | null, v?: 'top' | 'center' | 'bottom'): void;
  wrap(): void;
  merge(kind: 'center' | 'across' | 'merge' | 'unmerge'): void;
  numFmt(code: string | 'custom'): void;
  decimals(delta: number): void;
  insert(what: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'sheet'): void;
  remove(what: 'rows' | 'cols' | 'sheet'): void;
  sort(asc: boolean): void;
  filter(): void;
  find(replace: boolean): void;
  freeze(kind: 'panes' | 'row' | 'col' | 'none'): void;
}

const FONTS = ['Calibri', 'Aptos', 'Arial', 'Cambria', 'Courier New', 'Georgia', 'Helvetica', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

const PALETTE = [
  ['000000', '434343', '666666', '999999', 'B7B7B7', 'CCCCCC', 'D9D9D9', 'EFEFEF', 'F3F3F3', 'FFFFFF'],
  ['980000', 'FF0000', 'FF9900', 'FFFF00', '00FF00', '00FFFF', '4A86E8', '0000FF', '9900FF', 'FF00FF'],
  ['E6B8AF', 'F4CCCC', 'FCE5CD', 'FFF2CC', 'D9EAD3', 'D0E0E3', 'C9DAF8', 'CFE2F3', 'D9D2E9', 'EAD1DC'],
  ['DD7E6B', 'EA9999', 'F9CB9C', 'FFE599', 'B6D7A8', 'A2C4C9', 'A4C2F4', '9FC5E8', 'B4A7D6', 'D5A6BD'],
  ['CC4125', 'E06666', 'F6B26B', 'FFD966', '93C47D', '76A5AF', '6D9EEB', '6FA8DC', '8E7CC3', 'C27BA0'],
  ['A61C00', 'CC0000', 'E69138', 'F1C232', '6AA84F', '45818E', '3C78D8', '3D85C6', '674EA7', 'A64D79'],
  ['5B0F00', '660000', '783F04', '7F6000', '274E13', '0C343D', '1C4587', '073763', '20124D', '4C1130'],
];

const svg = (d: string): string => `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round">${d}</svg>`;
const I = {
  undo: svg('<path d="M5 3 2 6l3 3"/><path d="M2 6h7a4 4 0 0 1 0 8H6"/>'),
  redo: svg('<path d="m11 3 3 3-3 3"/><path d="M14 6H7a4 4 0 0 0 0 8h3"/>'),
  painter: svg('<rect x="3" y="2" width="9" height="4" rx="1"/><path d="M12 4h2v4H8v2"/><path d="M8 10v4"/>'),
  clear: svg('<path d="M3 3h10M8 3 6 13M10 9l4 4m0-4-4 4"/>'),
  textColor: svg('<path d="m4.5 11 3.5-9 3.5 9M6 7.5h4"/>'),
  fill: svg('<path d="m3 8 5-5 5 5-5 5z"/><path d="M13 11c0 1 .7 2 1.2 2s.8-1 .8-2"/>'),
  borders: svg('<rect x="2.5" y="2.5" width="11" height="11"/><path d="M8 2.5v11M2.5 8h11" stroke-dasharray="1 1.5"/>'),
  left: svg('<path d="M2 3h12M2 6.5h8M2 10h12M2 13.5h8"/>'),
  center: svg('<path d="M2 3h12M4 6.5h8M2 10h12M4 13.5h8"/>'),
  right: svg('<path d="M2 3h12M6 6.5h8M2 10h12M6 13.5h8"/>'),
  top: svg('<path d="M2 2.5h12M8 5v9M5.5 7.5 8 5l2.5 2.5"/>'),
  middle: svg('<path d="M2 8h12M8 2v4M8 10v4"/>'),
  bottom: svg('<path d="M2 13.5h12M8 2v9M5.5 8.5 8 11l2.5-2.5"/>'),
  wrap: svg('<path d="M2 3h12M2 7h9a2.5 2.5 0 0 1 0 5H8m1.5-1.8L8 12l1.5 1.8M2 12h3"/>'),
  merge: svg('<rect x="1.5" y="3.5" width="13" height="9"/><path d="m4 8 2-1.5v3zM12 8l-2-1.5v3z"/>'),
  incDec: '<span class="snx-xlsx-tbtext">.0<sub>+</sub></span>',
  decDec: '<span class="snx-xlsx-tbtext">.0<sub>−</sub></span>',
  currency: '<span class="snx-xlsx-tbtext">$</span>',
  percent: '<span class="snx-xlsx-tbtext">%</span>',
  comma: '<span class="snx-xlsx-tbtext">,</span>',
  insert: svg('<rect x="2" y="2" width="12" height="12"/><path d="M8 5v6M5 8h6"/>'),
  remove: svg('<rect x="2" y="2" width="12" height="12"/><path d="M5 8h6"/>'),
  sort: svg('<path d="M4 3v10M2 11l2 2 2-2M9 4h5M9 8h4M9 12h3"/>'),
  filter: svg('<path d="M2 3h12L9.5 8.5V13l-3 1V8.5z"/>'),
  find: svg('<circle cx="7" cy="7" r="4.5"/><path d="m10.5 10.5 3.5 3.5"/>'),
};

export class Ribbon {
  private els = new Map<string, HTMLElement>();
  private textBar: HTMLElement | null = null;
  private fillBar: HTMLElement | null = null;
  private lastText = 'FF0000';
  private lastFill = 'FFFF00';
  private borderStyle: BorderStyle = 'thin';
  private borderColor = '000000';

  constructor(private tb: Toolbar, private t: T, private a: RibbonActions) {
    this.build();
  }

  private btn(id: string, label: string, icon: string, run: () => void, toggle = false): HTMLButtonElement {
    const b = h('button', { type: 'button', class: 'snx-tb-btn', title: this.t(label), 'aria-label': this.t(label), 'data-testid': `xlsx-tb-${id}` });
    b.innerHTML = icon;
    if (toggle) b.setAttribute('aria-pressed', 'false');
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', run);
    this.els.set(id, b);
    return b;
  }

  private select(id: string, label: string, options: { value: string; label: string }[], run: (v: string) => void, width: number): HTMLSelectElement {
    const s = h('select', { class: 'snx-tb-select', title: this.t(label), 'aria-label': this.t(label), 'data-testid': `xlsx-tb-${id}` });
    s.style.width = width + 'px';
    for (const o of options) s.append(h('option', { value: o.value }, o.label));
    s.addEventListener('change', () => run(s.value));
    this.els.set(id, s);
    return s;
  }

  private group(...items: HTMLElement[]): void {
    const g = h('div', { class: 'snx-tb-group snx-edit-only' }, ...items);
    // Keep formatting groups before the view group (zoom / print) built by the shell.
    this.tb.el.insertBefore(g, this.tb.el.lastElementChild);
  }

  private colorButton(id: string, label: string, icon: string, kind: 'text' | 'fill'): HTMLElement {
    const main = this.btn(id, label, icon, () => (kind === 'text' ? this.a.font({ color: this.lastText }) : this.a.fill(this.lastFill)));
    const bar = h('span', { class: 'snx-xlsx-colorbar' });
    bar.style.background = '#' + (kind === 'text' ? this.lastText : this.lastFill);
    main.append(bar);
    if (kind === 'text') this.textBar = bar;
    else this.fillBar = bar;
    const more = menuButton(() => this.a.host(), label, '', () => this.palette(kind), this.t, `xlsx-tb-${id}-more`);
    more.classList.add('snx-xlsx-ddonly');
    return h('span', { class: 'snx-xlsx-split' }, main, more);
  }

  private palette(kind: 'text' | 'fill'): MenuEntry[] {
    const grid = h('div', { class: 'snx-xlsx-palette', 'data-testid': `xlsx-palette-${kind}` });
    const pick = (hex: string | null): void => {
      closeMenus();
      if (kind === 'text') {
        if (hex) {
          this.lastText = hex;
          if (this.textBar) this.textBar.style.background = '#' + hex;
        }
        this.a.font({ color: hex });
      } else {
        if (hex) {
          this.lastFill = hex;
          if (this.fillBar) this.fillBar.style.background = '#' + hex;
        }
        this.a.fill(hex);
      }
    };
    for (const row of PALETTE) {
      for (const hex of row) {
        const sw = h('button', { type: 'button', class: 'snx-xlsx-swatch', title: '#' + hex, 'data-color': hex, 'aria-label': '#' + hex });
        sw.style.background = '#' + hex;
        sw.addEventListener('mousedown', (e) => e.preventDefault());
        sw.addEventListener('click', () => pick(hex));
        grid.append(sw);
      }
    }
    const custom = h('input', { type: 'color', class: 'snx-xlsx-custom-color', 'aria-label': this.t('Custom color') });
    custom.addEventListener('change', () => pick(custom.value.slice(1).toUpperCase()));
    const none = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': `xlsx-palette-${kind}-none` }, this.t(kind === 'text' ? 'Automatic' : 'No fill'));
    none.addEventListener('mousedown', (e) => e.preventDefault());
    none.addEventListener('click', () => pick(null));
    return [{ id: 'none', label: '', el: none }, { id: 'grid', label: '', el: grid }, { id: 'custom', label: '', el: h('label', { class: 'snx-xlsx-field row' }, h('span', {}, this.t('Custom…')), custom) }];
  }

  private build(): void {
    const t = this.t;
    const a = this.a;
    // History & painter
    const painter = this.btn('painter', 'Format painter', I.painter, () => a.painter(false));
    painter.addEventListener('dblclick', () => a.painter(true));
    this.group(
      this.btn('undo', 'Undo', I.undo, () => a.undo()),
      this.btn('redo', 'Redo', I.redo, () => a.redo()),
      painter,
      this.btn('clearFormat', 'Clear formatting', I.clear, () => a.clearFormats()),
    );
    // Font
    this.group(
      this.select('fontFamily', 'Font', FONTS.map((f) => ({ value: f, label: f })), (v) => a.font({ name: v }), 120),
      this.select('fontSize', 'Font size', SIZES.map((s) => ({ value: String(s), label: String(s) })), (v) => a.font({ sz: +v }), 56),
      this.btn('bold', 'Bold (Ctrl+B)', '<b class="snx-xlsx-tbtext">B</b>', () => a.font({ b: !this.isOn('bold') }), true),
      this.btn('italic', 'Italic (Ctrl+I)', '<i class="snx-xlsx-tbtext">I</i>', () => a.font({ i: !this.isOn('italic') }), true),
      this.btn('underline', 'Underline (Ctrl+U)', '<u class="snx-xlsx-tbtext">U</u>', () => a.font({ u: !this.isOn('underline') }), true),
      this.btn('strike', 'Strikethrough (Ctrl+5)', '<s class="snx-xlsx-tbtext">S</s>', () => a.font({ strike: !this.isOn('strike') }), true),
      this.colorButton('textColor', 'Text color', I.textColor, 'text'),
      this.colorButton('fillColor', 'Fill color', I.fill, 'fill'),
      menuButton(() => a.host(), 'Borders', I.borders, () => this.borderMenu(), t, 'xlsx-tb-borders'),
    );
    // Alignment
    this.group(
      this.btn('alignLeft', 'Align left', I.left, () => a.align(this.isOn('alignLeft') ? null : 'left'), true),
      this.btn('alignCenter', 'Center', I.center, () => a.align(this.isOn('alignCenter') ? null : 'center'), true),
      this.btn('alignRight', 'Align right', I.right, () => a.align(this.isOn('alignRight') ? null : 'right'), true),
      this.btn('alignTop', 'Top align', I.top, () => a.align(null, 'top'), true),
      this.btn('alignMiddle', 'Middle align', I.middle, () => a.align(null, 'center'), true),
      this.btn('alignBottom', 'Bottom align', I.bottom, () => a.align(null, 'bottom'), true),
      this.btn('wrap', 'Wrap text', I.wrap, () => a.wrap(), true),
      menuButton(() => a.host(), 'Merge cells', I.merge, () => [
        { id: 'center', label: 'Merge & center', run: () => a.merge('center') },
        { id: 'across', label: 'Merge across', run: () => a.merge('across') },
        { id: 'merge', label: 'Merge cells', run: () => a.merge('merge') },
        { id: 'unmerge', label: 'Unmerge cells', run: () => a.merge('unmerge') },
      ], t, 'xlsx-tb-merge'),
    );
    // Number
    this.group(
      this.select('numFmt', 'Number format', [...NUMBER_FORMATS.map((f) => ({ value: f.id, label: t(f.label) })), { value: 'custom', label: t('Custom…') }], (v) => {
        a.numFmt(v === 'custom' ? 'custom' : NUMBER_FORMATS.find((f) => f.id === v)!.code);
      }, 110),
      this.btn('currency', 'Accounting format', I.currency, () => a.numFmt(NUMBER_FORMATS.find((f) => f.id === 'accounting')!.code)),
      this.btn('percent', 'Percent style', I.percent, () => a.numFmt('0%')),
      this.btn('comma', 'Comma style', I.comma, () => a.numFmt(COMMA_STYLE)),
      this.btn('incDecimals', 'Increase decimals', I.incDec, () => a.decimals(1)),
      this.btn('decDecimals', 'Decrease decimals', I.decDec, () => a.decimals(-1)),
    );
    // Cells / data
    this.group(
      menuButton(() => a.host(), 'Insert', I.insert, () => [
        { id: 'rowAbove', label: 'Insert rows above', run: () => a.insert('rowAbove') },
        { id: 'rowBelow', label: 'Insert rows below', run: () => a.insert('rowBelow') },
        { id: 'colLeft', label: 'Insert columns left', run: () => a.insert('colLeft') },
        { id: 'colRight', label: 'Insert columns right', run: () => a.insert('colRight') },
        'sep',
        { id: 'sheet', label: 'Insert sheet', run: () => a.insert('sheet') },
      ], t, 'xlsx-tb-insert'),
      menuButton(() => a.host(), 'Delete', I.remove, () => [
        { id: 'rows', label: 'Delete rows', run: () => a.remove('rows') },
        { id: 'cols', label: 'Delete columns', run: () => a.remove('cols') },
        'sep',
        { id: 'sheet', label: 'Delete sheet', run: () => a.remove('sheet') },
      ], t, 'xlsx-tb-delete'),
      menuButton(() => a.host(), 'Sort', I.sort, () => [
        { id: 'asc', label: 'Sort A to Z', run: () => a.sort(true) },
        { id: 'desc', label: 'Sort Z to A', run: () => a.sort(false) },
      ], t, 'xlsx-tb-sort'),
      this.btn('filter', 'Filter (Ctrl+Shift+L)', I.filter, () => a.filter(), true),
      this.btn('find', 'Find and replace (Ctrl+F)', I.find, () => a.find(true)),
    );
  }

  private borderMenu(): MenuEntry[] {
    const a = this.a;
    const items: MenuEntry[] = BORDER_PRESETS.map((p) => ({ id: p.id, label: p.label, run: () => a.borders(p.id, this.borderStyle, this.borderColor) }));
    items.push('sep');
    const styles: [BorderStyle, string][] = [['thin', 'Thin line'], ['medium', 'Medium line'], ['thick', 'Thick line'], ['dashed', 'Dashed line'], ['dotted', 'Dotted line'], ['double', 'Double line']];
    for (const [s, label] of styles) items.push({ id: 'style-' + s, label, checked: this.borderStyle === s, run: () => (this.borderStyle = s) });
    const color = h('input', { type: 'color', value: '#' + this.borderColor.toLowerCase(), 'aria-label': this.t('Border color'), 'data-testid': 'xlsx-border-color' });
    color.addEventListener('change', () => (this.borderColor = color.value.slice(1).toUpperCase()));
    items.push({ id: 'color', label: '', el: h('label', { class: 'snx-xlsx-field row' }, h('span', {}, this.t('Border color')), color) });
    return items;
  }

  private isOn(id: string): boolean {
    return this.els.get(id)?.classList.contains('active') ?? false;
  }

  private setOn(id: string, on: boolean): void {
    const e = this.els.get(id);
    if (!e) return;
    if (e.classList.contains('active') !== on) e.classList.toggle('active', on);
    e.setAttribute('aria-pressed', String(on));
  }

  private setVal(id: string, v: string): void {
    const e = this.els.get(id) as HTMLSelectElement | undefined;
    if (!e) return;
    if (![...e.options].some((o) => o.value === v)) e.append(h('option', { value: v }, v));
    if (e.value !== v) e.value = v;
  }

  /** Show the active cell's format. */
  reflect(st: { font: { name?: string; sz?: number; b?: boolean; i?: boolean; u?: string; strike?: boolean }; numFmt: string; h?: string; v?: string; wrap?: boolean }, filterOn: boolean, painterOn: boolean): void {
    this.setVal('fontFamily', st.font.name ?? 'Calibri');
    this.setVal('fontSize', String(st.font.sz ?? 11));
    this.setOn('bold', !!st.font.b);
    this.setOn('italic', !!st.font.i);
    this.setOn('underline', !!st.font.u && st.font.u !== 'none');
    this.setOn('strike', !!st.font.strike);
    this.setOn('alignLeft', st.h === 'left');
    this.setOn('alignCenter', st.h === 'center' || st.h === 'centerContinuous');
    this.setOn('alignRight', st.h === 'right');
    this.setOn('alignTop', st.v === 'top');
    this.setOn('alignMiddle', st.v === 'center');
    this.setOn('alignBottom', !st.v || st.v === 'bottom');
    this.setOn('wrap', !!st.wrap);
    this.setOn('filter', filterOn);
    this.setOn('painter', painterOn);
    const p = presetFor(st.numFmt);
    this.setVal('numFmt', p);
  }

  setEnabled(id: string, on: boolean): void {
    const e = this.els.get(id) as HTMLButtonElement | undefined;
    if (e) e.disabled = !on;
  }

  /** Open the colour palette for tests / keyboard users. */
  openPalette(kind: 'text' | 'fill', x: number, y: number): void {
    popupMenu(this.a.host(), x, y, this.palette(kind), this.t, `xlsx-tb-${kind === 'text' ? 'textColor' : 'fillColor'}-more-menu`);
  }
}
