/**
 * In-cell editor: a textarea over the cell with a colour "mirror" underneath (so formula references
 * are coloured like Excel), growing with its content. Supports Enter/Edit/Point modes, reference
 * insertion by arrow keys or by clicking/dragging on the grid, F4 absolute toggling, function
 * autocomplete and a signature hint. The formula bar is kept in sync both ways.
 *
 * Per keystroke the work is: tokenize the formula text (short), rebuild a few spans, one layout read
 * for sizing, and an overlay-only repaint for the reference boxes. No cell-canvas repaint.
 */
import { h } from '../../core/dom';
import type { Range, Sheet } from '../model';
import { quoteSheet } from '../../formula/refs';
import type { SheetView } from '../view/sheetView';
import type { FormulaBar } from '../view/chrome';
import { analyzeRefs, canInsertRef, cycleAbsolute, fnContext, identBefore, rangeText, refAt, segments, type RefInfo } from './formulaAssist';
import { completions, signature } from './fnhelp';

type T = (s: string) => string;

export interface CommitKey {
  key: 'Enter' | 'Tab' | 'none' | 'arrow';
  shift: boolean;
  ctrl: boolean;
  /** For 'arrow': the original event, replayed on the grid after the commit. */
  event?: KeyboardEvent;
}

export interface CellEditorHost {
  view: SheetView;
  formulaBar: FormulaBar;
  t: T;
  /** Write the text; return false to keep editing (invalid formula). */
  commit(row: number, col: number, text: string, how: CommitKey): boolean;
  /** Editing ended (commit or cancel). */
  ended(): void;
  /** Called on every change of the text (formula bar sync is done here). */
  changed?(text: string): void;
  /** Show `sheet` again (the edited cell's sheet, after pointing at cells of another sheet). */
  returnTo?(sheet: Sheet): void;
}

type Mode = 'enter' | 'edit';

export class CellEditor {
  readonly el: HTMLDivElement;
  readonly ta: HTMLTextAreaElement;
  private mirror: HTMLDivElement;
  private list: HTMLDivElement;
  private hint: HTMLDivElement;
  private measureCtx: CanvasRenderingContext2D | null = null;
  active = false;
  row = 0;
  col = 0;
  mode: Mode = 'enter';
  /** Which input has the focus: the in-cell textarea or the formula bar. */
  source: 'cell' | 'bar' = 'cell';
  private original = '';
  private point: { start: number; end: number; anchor: { row: number; col: number }; cur: { row: number; col: number } } | null = null;
  private pointDrag = false;
  private items: string[] = [];
  private itemIndex = 0;
  private font = '';
  private lineH = 18;
  private wrap = false;
  private cellBox = { x: 0, y: 0, w: 0, h: 0 };
  private refs: RefInfo[] = [];
  /** Sheet of the edited cell (the view may show another sheet while pointing at references). */
  private home: Sheet | null = null;

  constructor(private host: CellEditorHost) {
    this.ta = h('textarea', { class: 'snx-xlsx-ce-input', spellcheck: false, 'data-testid': 'xlsx-cell-editor', 'aria-label': host.t('Cell editor'), rows: 1 });
    this.mirror = h('div', { class: 'snx-xlsx-ce-mirror', 'aria-hidden': 'true' });
    this.el = h('div', { class: 'snx-xlsx-ce', style: 'display:none' }, this.mirror, this.ta);
    this.list = h('div', { class: 'snx-xlsx-ac', role: 'listbox', 'data-testid': 'xlsx-autocomplete', style: 'display:none' });
    this.hint = h('div', { class: 'snx-xlsx-hint', 'data-testid': 'xlsx-fn-hint', style: 'display:none' });
    host.view.layer.append(this.el, this.list, this.hint);
    for (const n of [this.el, this.list, this.hint]) n.addEventListener('pointerdown', (e) => e.stopPropagation());
    this.ta.addEventListener('keydown', this.onKey);
    this.ta.addEventListener('input', this.onInput);
    this.ta.addEventListener('blur', this.onBlur);
    this.ta.addEventListener('click', () => this.dropPoint());
    this.list.addEventListener('mousedown', (e) => e.preventDefault());
    host.view.events.on('scroll', () => this.active && this.layout());
    host.view.events.on('zoom', () => this.active && this.restyle());
  }

  get input(): HTMLTextAreaElement {
    return this.source === 'bar' ? this.host.formulaBar.input : this.ta;
  }

  get text(): string {
    return this.input.value;
  }

  isFormula(): boolean {
    return this.text.startsWith('=');
  }

  // ----- lifecycle ---------------------------------------------------------------------------

  /** Start editing (row, col) with `text`. `mode` 'enter' = typing replaced the cell; 'edit' = F2/double-click. */
  begin(row: number, col: number, text: string, mode: Mode, source: 'cell' | 'bar' = 'cell', original?: string): void {
    this.active = true;
    this.row = row;
    this.col = col;
    this.mode = mode;
    this.source = source;
    this.original = original ?? text;
    this.point = null;
    this.home = this.host.view.sheet;
    this.el.style.display = '';
    this.restyle();
    this.ta.value = text;
    if (source === 'cell') {
      this.ta.focus({ preventScroll: true });
      const end = text.length;
      this.ta.setSelectionRange(end, end);
    }
    this.update();
  }

  /** Make the in-cell textarea the focused input (keeps text). */
  focusCell(): void {
    this.source = 'cell';
    this.ta.focus({ preventScroll: true });
  }

  cancel(): void {
    if (!this.active) return;
    this.goHome();
    this.host.formulaBar.input.value = this.original;
    this.finish();
  }

  /** Commit; returns false when the host rejected the text (editing continues). */
  commit(how: CommitKey): boolean {
    if (!this.active) return true;
    const text = this.text;
    this.goHome();
    if (!this.host.commit(this.row, this.col, text, how)) return false;
    this.finish();
    return true;
  }

  /** True while the view shows another sheet than the edited cell's (cross-sheet point mode). */
  get away(): boolean {
    return this.active && this.home !== null && this.host.view.sheet !== this.home;
  }

  /**
   * The visible sheet changed while editing. On another sheet the formula is edited in the formula bar
   * and clicks insert Sheet!A1 references; back on the home sheet the in-cell editor reappears.
   */
  sheetChanged(): void {
    if (!this.active) return;
    if (this.away) {
      this.el.style.display = 'none';
      this.list.style.display = 'none';
      this.hint.style.display = 'none';
      const bar = this.host.formulaBar.input;
      bar.value = this.ta.value;
      this.source = 'bar';
      this.point = null;
      bar.focus({ preventScroll: true });
      bar.setSelectionRange(bar.value.length, bar.value.length);
      this.update();
    } else {
      this.el.style.display = '';
      this.restyle();
      this.update();
    }
  }

  private goHome(): void {
    if (!this.away || !this.home) return;
    const text = this.text;
    this.host.returnTo?.(this.home);
    this.ta.value = text;
    this.host.formulaBar.input.value = text;
    this.el.style.display = '';
  }

  private finish(): void {
    this.active = false;
    this.point = null;
    this.home = null;
    this.el.style.display = 'none';
    this.list.style.display = 'none';
    this.hint.style.display = 'none';
    this.host.view.extra = [];
    this.host.view.requestRender();
    const wasFocused = document.activeElement === this.ta || document.activeElement === this.host.formulaBar.input;
    if (document.activeElement === this.host.formulaBar.input) this.host.formulaBar.input.blur();
    if (wasFocused) this.host.view.focus();
    this.host.ended();
  }

  // ----- appearance --------------------------------------------------------------------------

  /** Font, colours and alignment from the cell's format. */
  private restyle(): void {
    const view = this.host.view;
    const env = view.paintEnv;
    const xr = env.styles.get(view.sheet.getStyle(this.row, this.col));
    this.font = env.styles.font(xr, view.zoom);
    this.lineH = Math.ceil(xr.sizePt * (96 / 72) * view.zoom * 1.25);
    this.wrap = xr.wrap;
    const st = this.el.style;
    st.font = this.font;
    st.lineHeight = this.lineH + 'px';
    st.background = xr.fill ?? '#ffffff';
    st.color = xr.color;
    st.textAlign = xr.halign === 'center' || xr.halign === 'right' ? xr.halign : 'left';
    st.textDecoration = [xr.underline ? 'underline' : '', xr.strike ? 'line-through' : ''].filter(Boolean).join(' ');
    this.ta.style.caretColor = xr.color;
    this.layout();
  }

  /** Position over the cell and grow to fit the text (right, then down). */
  private layout(): void {
    if (this.away) return;
    const view = this.host.view;
    const box = view.cellRect(this.row, this.col);
    this.cellBox = box;
    const st = this.el.style;
    st.left = box.x + 'px';
    st.top = box.y + 'px';
    const maxW = Math.max(box.w, view.el.clientWidth - box.x - 4);
    const lines = this.text.split('\n');
    let textW = 0;
    const ctx = this.ctx();
    if (ctx) {
      ctx.font = this.font;
      for (const l of lines) textW = Math.max(textW, ctx.measureText(l || ' ').width);
    }
    const pad = 8;
    const w = this.wrap ? box.w : Math.min(maxW, Math.max(box.w, Math.ceil(textW + pad + this.lineH * 0.6)));
    st.width = w + 'px';
    const soft = this.wrap || textW + pad > maxW;
    this.el.classList.toggle('wrap', soft);
    st.height = 'auto';
    const contentH = soft ? this.mirror.scrollHeight : lines.length * this.lineH + 4;
    const maxH = Math.max(box.h, view.el.clientHeight - box.y - 4);
    st.height = Math.min(maxH, Math.max(box.h, contentH)) + 'px';
    this.placePopups();
  }

  private ctx(): CanvasRenderingContext2D | null {
    if (!this.measureCtx) this.measureCtx = document.createElement('canvas').getContext('2d');
    return this.measureCtx;
  }

  private placePopups(): void {
    const top = parseFloat(this.el.style.top) + parseFloat(this.el.style.height || '0') + 2;
    const left = parseFloat(this.el.style.left);
    this.list.style.left = left + 'px';
    this.list.style.top = top + 'px';
    this.hint.style.left = left + 'px';
    if (this.list.style.display === 'none') this.hint.style.top = top + 'px';
    else this.hint.style.top = top + this.list.offsetHeight + 2 + 'px';
  }

  // ----- updates -----------------------------------------------------------------------------

  private onInput = (): void => {
    if (!this.pointDrag) this.point = null;
    this.update();
  };

  /** The formula bar changed (it is the source of truth while focused). */
  syncFromBar(): void {
    if (!this.active) return;
    this.ta.value = this.host.formulaBar.input.value;
    this.point = null;
    this.update();
  }

  /** Recompute mirror colours, reference boxes, size, autocomplete and hint. */
  update(): void {
    const text = this.text;
    if (this.source === 'bar') this.ta.value = text;
    else if (this.host.formulaBar.input.value !== text) this.host.formulaBar.input.value = text;
    this.refs = text.startsWith('=') ? analyzeRefs(text) : [];
    this.renderMirror(text);
    const view = this.host.view;
    const name = view.sheet.name.toLowerCase();
    view.extra = this.refs.filter((r) => r.sheet === null || r.sheet.toLowerCase() === name).map((r) => ({ range: r.range, color: r.color }));
    view.requestRender();
    this.layout();
    this.updateAssist();
    this.host.changed?.(text);
  }

  private renderMirror(text: string): void {
    const m = this.mirror;
    if (!this.refs.length) {
      m.textContent = text + '​';
      return;
    }
    const frag = document.createDocumentFragment();
    for (const s of segments(text, this.refs)) {
      const part = text.slice(s.start, s.end);
      if (s.color) {
        const sp = document.createElement('span');
        sp.style.color = s.color;
        sp.textContent = part;
        frag.append(sp);
      } else frag.append(part);
    }
    frag.append('​');
    m.replaceChildren(frag);
  }

  private updateAssist(): void {
    const input = this.input;
    const text = input.value;
    const caret = input.selectionStart ?? text.length;
    const id = this.source === 'cell' && text.startsWith('=') ? identBefore(text, caret) : null;
    this.items = id ? completions(id.prefix) : [];
    if (this.items.length === 1 && this.items[0] === id?.prefix.toUpperCase()) this.items = [];
    if (this.items.length) {
      this.itemIndex = Math.min(this.itemIndex, this.items.length - 1);
      this.list.replaceChildren(...this.items.map((n, i) => {
        const it = h('div', { class: 'snx-xlsx-ac-item' + (i === this.itemIndex ? ' active' : ''), role: 'option', 'data-testid': 'xlsx-autocomplete-item' }, n);
        it.addEventListener('click', () => this.accept(i));
        return it;
      }));
      this.list.style.display = '';
    } else {
      this.itemIndex = 0;
      this.list.style.display = 'none';
    }
    const ctx = text.startsWith('=') ? fnContext(text, caret) : null;
    const sig = ctx ? signature(ctx.name) : null;
    if (sig) {
      const parts: (string | HTMLElement)[] = [sig.name + '('];
      sig.args.forEach((a, i) => {
        if (i) parts.push(', ');
        const cur = i === ctx!.arg || (a === '...' && ctx!.arg >= i) || (i === sig.args.length - 1 && ctx!.arg > i && sig.args.includes('...'));
        parts.push(cur ? h('b', {}, a) : a);
      });
      parts.push(')');
      this.hint.replaceChildren(...parts);
      this.hint.style.display = '';
    } else this.hint.style.display = 'none';
    this.placePopups();
  }

  /** Insert the selected function name. */
  private accept(i: number): void {
    const name = this.items[i];
    const input = this.input;
    const caret = input.selectionStart ?? input.value.length;
    const id = identBefore(input.value, caret);
    if (!name || !id) return;
    input.setRangeText(name + '(', id.start, caret, 'end');
    this.items = [];
    this.update();
    input.focus();
  }

  // ----- keyboard ----------------------------------------------------------------------------

  private onKey = (e: KeyboardEvent): void => {
    e.stopPropagation();
    if (e.isComposing || e.keyCode === 229) return;
    const k = e.key;
    const listOpen = this.items.length > 0 && this.list.style.display !== 'none';
    if (listOpen && (k === 'ArrowDown' || k === 'ArrowUp')) {
      e.preventDefault();
      const n = this.items.length;
      this.itemIndex = (this.itemIndex + (k === 'ArrowDown' ? 1 : -1) + n) % n;
      this.updateAssist();
      return;
    }
    if (listOpen && (k === 'Tab' || (k === 'Enter' && !e.altKey && !e.ctrlKey && !e.metaKey))) {
      e.preventDefault();
      this.accept(this.itemIndex);
      return;
    }
    if (k === 'Escape') {
      e.preventDefault();
      if (listOpen) {
        this.items = [];
        this.list.style.display = 'none';
        return;
      }
      this.cancel();
      return;
    }
    if (k === 'Enter') {
      e.preventDefault();
      if (e.altKey) {
        this.ta.setRangeText('\n', this.ta.selectionStart, this.ta.selectionEnd, 'end');
        this.update();
        return;
      }
      this.commit({ key: 'Enter', shift: e.shiftKey, ctrl: e.ctrlKey || e.metaKey });
      return;
    }
    if (k === 'Tab') {
      e.preventDefault();
      this.commit({ key: 'Tab', shift: e.shiftKey, ctrl: false });
      return;
    }
    if (k === 'F2') {
      e.preventDefault();
      this.mode = this.mode === 'enter' ? 'edit' : 'enter';
      this.point = null;
      return;
    }
    if (k === 'F4') {
      e.preventDefault();
      this.toggleAbsolute();
      return;
    }
    if (k.startsWith('Arrow') && this.mode === 'enter' && !e.altKey) {
      const d = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k] as [number, number] | undefined;
      if (!d) return;
      const caret = this.ta.selectionStart;
      if (this.point || (caret === this.ta.selectionEnd && canInsertRef(this.ta.value, caret))) {
        e.preventDefault();
        this.movePoint(d[0], d[1], e.shiftKey);
        return;
      }
      e.preventDefault();
      this.commit({ key: 'arrow', shift: e.shiftKey, ctrl: e.ctrlKey || e.metaKey, event: e });
      return;
    }
    if (k.startsWith('Arrow') || k === 'Home' || k === 'End') {
      // Caret moves in edit mode; leaving point mode.
      this.point = null;
      setTimeout(() => this.updateAssist(), 0);
    }
  };

  private onBlur = (): void => {
    setTimeout(() => {
      if (!this.active) return;
      const a = document.activeElement;
      if (a === this.ta || a === this.host.formulaBar.input || this.el.contains(a) || this.list.contains(a)) return;
      // Focus went elsewhere in the page (not a toolbar button, which keeps focus): commit.
      if (a && a !== document.body && !this.host.view.el.contains(a)) this.commit({ key: 'none', shift: false, ctrl: false });
    }, 0);
  };

  private dropPoint(): void {
    this.point = null;
    this.updateAssist();
  }

  private toggleAbsolute(): void {
    const input = this.input;
    const caret = input.selectionStart ?? 0;
    const r = refAt(input.value, caret);
    if (!r) return;
    const next = cycleAbsolute(input.value.slice(r.start, r.end));
    input.setRangeText(next, r.start, r.end, 'end');
    this.update();
  }

  // ----- point mode --------------------------------------------------------------------------

  /** True when a click on the grid should insert a reference instead of committing. */
  wantsPointer(): boolean {
    if (!this.active || !this.isFormula()) return false;
    if (this.point) return true;
    const input = this.input;
    const caret = input.selectionStart ?? input.value.length;
    return caret === input.selectionEnd && canInsertRef(input.value, caret);
  }

  /** Insert/replace the pointed reference for a cell or range. */
  private setPointRange(r: Range): void {
    const input = this.input;
    const ref = this.away ? quoteSheet(this.host.view.sheet.name) + '!' + rangeText(r) : rangeText(r);
    if (this.point) {
      input.setRangeText(ref, this.point.start, this.point.end, 'end');
      this.point.end = this.point.start + ref.length;
    } else {
      const caret = input.selectionStart ?? input.value.length;
      input.setRangeText(ref, caret, input.selectionEnd ?? caret, 'end');
      this.point = { start: caret, end: caret + ref.length, anchor: { row: r.r1, col: r.c1 }, cur: { row: r.r2, col: r.c2 } };
    }
    input.setSelectionRange(this.point.end, this.point.end);
    this.update();
    this.host.view.scrollToCell(this.point.cur.row, this.point.cur.col);
  }

  private movePoint(dr: number, dc: number, extend: boolean): void {
    const base = this.point ? this.point.cur : { row: this.row, col: this.col };
    const cur = { row: Math.max(0, base.row + dr), col: Math.max(0, base.col + dc) };
    const anchor = this.point && extend ? this.point.anchor : cur;
    const r: Range = { r1: Math.min(anchor.row, cur.row), c1: Math.min(anchor.col, cur.col), r2: Math.max(anchor.row, cur.row), c2: Math.max(anchor.col, cur.col) };
    this.setPointRange(r);
    if (this.point) {
      this.point.anchor = anchor;
      this.point.cur = cur;
    }
  }

  /** Pointer down on a grid cell while a reference can be inserted: insert it and follow the drag. */
  pointerDown(row: number, col: number, shift: boolean): void {
    const anchor = shift && this.point ? this.point.anchor : { row, col };
    const r: Range = { r1: Math.min(anchor.row, row), c1: Math.min(anchor.col, col), r2: Math.max(anchor.row, row), c2: Math.max(anchor.col, col) };
    this.pointDrag = true;
    this.setPointRange(r);
    if (this.point) {
      this.point.anchor = anchor;
      this.point.cur = { row, col };
    }
  }

  pointerMove(row: number, col: number): void {
    if (!this.point || !this.pointDrag) return;
    const a = this.point.anchor;
    if (this.point.cur.row === row && this.point.cur.col === col) return;
    this.point.cur = { row, col };
    this.setPointRange({ r1: Math.min(a.row, row), c1: Math.min(a.col, col), r2: Math.max(a.row, row), c2: Math.max(a.col, col) });
  }

  pointerUp(): void {
    this.pointDrag = false;
    this.input.focus({ preventScroll: true });
  }

  destroy(): void {
    this.el.remove();
    this.list.remove();
    this.hint.remove();
  }

  /** Cell box in CSS px (tests / popups). */
  get box(): { x: number; y: number; w: number; h: number } {
    return this.cellBox;
  }
}
