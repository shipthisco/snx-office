/**
 * Editing controller: implements EditContext for the XlsxEditor and wires the in-cell editor, the
 * formula bar, keyboard shortcuts, clipboard events, the fill handle, double-click editing and the
 * feature modules (ribbon, find, filter, tabs). It is created by the editor shell and is the only
 * place that knows all the pieces.
 */
import type { XlsxEditor } from '../view/editor';
import type { XlsxExtras } from '../extras';
import { parseFormula, FormulaSyntaxError } from '../../formula/parser';
import { MAX_COL, MAX_ROW, type Range, type Sheet, type Workbook } from '../model';
import { cycleActive, isSingleCell, lastRange, moveTo, stepCell, type Selection } from '../view/selection';
import { editText } from '../view/text';
import { CalcBridge } from './calc';
import { CellEditor, type CommitKey } from './cellEditor';
import { Ops, type EditContext } from './ops';
import { StructureOps } from './structure';
import { Transfer } from './transfer';
import { SortFilterOps } from './sortFilter';
import { FindPanel } from './findPanel';
import { FilterUi } from './filterUi';
import { TabsUi } from './tabsUi';
import { Commands } from './commands';
import { normalizeFormula, parseInput } from './input';
import { editRuns } from './richEdit';
import { closeMenus } from './menu';
import css from './edit.css?inline';

function injectCss(doc: Document): void {
  if (doc.head.querySelector('style[data-snx-office="xlsx-edit"]')) return;
  const s = doc.createElement('style');
  s.dataset['snxOffice'] = 'xlsx-edit';
  s.textContent = css;
  doc.head.append(s);
}

export class XlsxEditing implements EditContext {
  readonly calc: CalcBridge;
  readonly ops: Ops;
  readonly structure: StructureOps;
  readonly transfer: Transfer;
  readonly sortFilter: SortFilterOps;
  readonly cellEditor: CellEditor;
  readonly find: FindPanel;
  readonly filterUi: FilterUi;
  readonly tabsUi: TabsUi;
  readonly commands: Commands;
  /** Set by the editor shell once created (conditional formats, drawings, comments...). */
  extras: XlsxExtras | null = null;
  private pasteValues = false;
  private fillDrag: { src: Range; dest: Range; copy: boolean } | null = null;
  private msgTimer: ReturnType<typeof setTimeout> | 0 = 0;
  private disposers: (() => void)[] = [];

  constructor(readonly ed: XlsxEditor) {
    injectCss(ed.host.ownerDocument);
    this.calc = new CalcBridge(() => this.ed.wb, (cells) => this.onCalc(cells));
    this.ops = new Ops(this);
    this.structure = new StructureOps(this, this.ops, () => this.afterSheets());
    this.transfer = new Transfer(this, this.ops);
    this.sortFilter = new SortFilterOps(this, this.ops);
    this.cellEditor = new CellEditor({
      view: ed.view,
      formulaBar: ed.formulaBar,
      t: ed.t,
      commit: (r, c, text, how) => this.commitEntry(r, c, text, how),
      ended: () => this.ed.syncChrome(),
      returnTo: (sheet) => this.showSheet(sheet),
    });
    this.wirePointAcrossSheets();
    this.find = new FindPanel(ed.host, ed.t, {
      wb: () => this.wb,
      activeSheet: () => this.wb.activeSheet,
      active: () => this.view.selection.active,
      select: (hit) => {
        if (hit.sheet !== this.wb.activeSheet) this.ed.showSheet(hit.sheet);
        this.view.setSelection(moveTo(this.view.nav, { row: hit.row, col: hit.col }));
      },
      replaceCells: (cells) => this.replaceCells(cells),
      canEdit: () => this.canEdit(),
      focusGrid: () => this.view.focus(),
    });
    this.filterUi = new FilterUi(ed.view, () => ed.host, ed.t, this.sortFilter, () => this.wb.date1904, () => this.canEdit());
    this.commands = new Commands(this);
    this.tabsUi = new TabsUi(ed.tabs, ed.t, this.structure, {
      wb: () => this.wb,
      host: () => ed.host,
      canEdit: () => this.canEdit(),
      show: (i) => this.ed.showSheet(i),
      message: (m) => this.message(m),
      hideSheet: (i) => this.commands.setSheetHidden(i, true),
      unhideSheet: (i) => this.commands.setSheetHidden(i, false),
    });
    this.wireFormulaBar();
    this.wireGrid();
  }

  // ----- EditContext -------------------------------------------------------------------------

  get wb(): Workbook {
    return this.ed.wb;
  }
  get view(): XlsxEditor['view'] {
    return this.ed.view;
  }
  get undo(): XlsxEditor['undoManager'] {
    return this.ed.undoManager;
  }
  canEdit(): boolean {
    return this.ed.mode === 'edit';
  }
  changed(): void {
    this.ed.markDirty();
    this.ed.syncChrome();
    this.filterUi.invalidate();
  }
  showSheet(sheet: Sheet): void {
    const i = this.wb.sheets.indexOf(sheet);
    if (i >= 0 && this.view.sheet !== sheet) this.ed.showSheet(i);
  }
  message(text: string): void {
    this.ed.status.setInfo(this.ed.t(text));
    if (this.msgTimer) clearTimeout(this.msgTimer);
    this.msgTimer = setTimeout(() => this.ed.status.setInfo(''), 5000);
  }

  // ----- lifecycle ---------------------------------------------------------------------------

  /** A new workbook was loaded (after the first paint). */
  loaded(): void {
    this.cellEditor.cancel();
    this.transfer.internal = null;
    this.calc.reset();
    this.filterUi.invalidate();
  }

  setMode(): void {
    if (!this.canEdit()) this.cellEditor.cancel();
    this.ed.formulaBar.setEditable(this.canEdit());
  }

  destroy(): void {
    this.calc.cancel();
    this.cellEditor.destroy();
    this.filterUi.close();
    closeMenus();
    for (const d of this.disposers) d();
  }

  private afterSheets(): void {
    const i = Math.min(this.wb.activeSheet, this.wb.sheets.length - 1);
    this.ed.showSheet(i < 0 ? 0 : i);
    this.ed.tabs.render(this.wb, this.wb.activeSheet);
  }

  /** Formula results changed: repaint just those cells. */
  private onCalc(cells: { sheet: string; row: number; col: number }[]): void {
    const view = this.view;
    if (!view.sheet) return;
    this.extras?.dataChanged();
    const name = view.sheet.name;
    let any = false;
    for (const c of cells) {
      if (c.sheet !== name) continue;
      view.invalidate({ r1: c.row, c1: c.col, r2: c.row, c2: c.col });
      any = true;
    }
    if (any) this.ed.syncChrome();
  }

  // ----- entry -------------------------------------------------------------------------------

  /** Begin editing the active cell. `text` null = keep the cell's content (F2 / double-click). */
  beginEdit(text: string | null, mode: 'enter' | 'edit'): boolean {
    if (!this.canEdit()) return false;
    const a = this.view.selection.active;
    const m = this.view.nav.mergeAt(a.row, a.col);
    const row = m ? m.r1 : a.row;
    const col = m ? m.c1 : a.col;
    this.view.scrollToCell(row, col);
    this.view.renderNow();
    const current = editText(this.view.sheet, row, col, this.wb.date1904);
    this.cellEditor.begin(row, col, text ?? current, mode, 'cell', current);
    return true;
  }

  private commitEntry(row: number, col: number, text: string, how: CommitKey): boolean {
    const sheet = this.view.sheet;
    const sel = this.view.selection;
    const original = editText(sheet, row, col, this.wb.date1904);
    const fill = how.key === 'Enter' && how.ctrl && (sel.ranges.length > 1 || !isSingleCell(sel.ranges[0]!));
    if (text.startsWith('=') && text.length > 1) {
      try {
        parseFormula(normalizeFormula(text.slice(1)));
      } catch (e) {
        if (e instanceof FormulaSyntaxError) {
          this.message('There is a problem with this formula. Check it and try again.');
          return false;
        }
        throw e;
      }
    }
    const runs = !fill && text !== original ? sheet.getRich(row, col) : undefined;
    const plain = runs ? parseInput(text, { currentFmt: this.wb.styles.resolve(sheet.getStyle(row, col)).numFmt, date1904: this.wb.date1904 }) : null;
    if (runs && plain?.kind === 'value' && typeof plain.value === 'string' && !plain.quotePrefix) {
      // a rich-text cell edited as text keeps its run formatting
      const next = editRuns(runs, text);
      this.ops.region(sheet, [{ r1: row, c1: col, r2: row, c2: col }], { label: 'Typing' }, () => sheet.setRichText(row, col, next));
    } else if (text !== original || fill) {
      this.ops.setEntry(row, col, text, fill ? sel.ranges : undefined);
      if (text.startsWith('=') && this.calc.isCircular(sheet.name, row, col))
        this.message('This formula contains a circular reference and is calculated as 0.');
    }
    // Move like Excel.
    const nav = this.view.nav;
    if (how.key === 'Enter' && !fill) {
      const next = cycleActive(sel, nav, false, how.shift) ?? moveTo(nav, stepCell(nav, sel.active, how.shift ? -1 : 1, 0));
      this.view.setSelection(next);
    } else if (how.key === 'Tab') {
      const next = cycleActive(sel, nav, true, how.shift) ?? moveTo(nav, stepCell(nav, sel.active, 0, how.shift ? -1 : 1));
      this.view.setSelection(next);
    } else if (how.key === 'arrow' && how.event) {
      const ev = how.event;
      queueMicrotask(() => this.view.defaultKey?.(new KeyboardEvent('keydown', { key: ev.key, shiftKey: ev.shiftKey, ctrlKey: ev.ctrlKey, metaKey: ev.metaKey })));
    }
    return true;
  }

  /** Replace contents (Find & Replace) in one undo step. */
  private replaceCells(cells: { row: number; col: number; text: string }[]): void {
    if (!cells.length) return;
    this.undo.transact(() => {
      for (const c of cells) this.ops.setEntry(c.row, c.col, c.text);
    });
  }

  // ----- cross-sheet references while typing a formula ----------------------------------------

  /** Clicking a sheet tab while a reference can be inserted keeps the formula open (Excel's point mode). */
  private wirePointAcrossSheets(): void {
    const tabs = this.ed.tabs;
    const keep = (e: Event): void => {
      const ce = this.cellEditor;
      if (ce.active && ce.isFormula() && (ce.away || ce.wantsPointer())) e.preventDefault(); // no blur -> no commit
    };
    tabs.el.addEventListener('pointerdown', keep, true);
    tabs.el.addEventListener('mousedown', keep, true);
    const prev = tabs.onSelect;
    tabs.onSelect = (i) => {
      prev?.(i);
      this.cellEditor.sheetChanged();
    };
    this.disposers.push(() => {
      tabs.el.removeEventListener('pointerdown', keep, true);
      tabs.el.removeEventListener('mousedown', keep, true);
    });
  }

  // ----- formula bar -------------------------------------------------------------------------

  private wireFormulaBar(): void {
    const fb = this.ed.formulaBar;
    fb.onInput = (text) => {
      if (!this.canEdit()) return;
      if (!this.cellEditor.active) {
        const a = this.view.selection.active;
        const m = this.view.nav.mergeAt(a.row, a.col);
        const row = m ? m.r1 : a.row;
        const col = m ? m.c1 : a.col;
        this.cellEditor.begin(row, col, text, 'edit', 'bar', editText(this.view.sheet, row, col, this.wb.date1904));
      } else {
        this.cellEditor.source = 'bar';
        this.cellEditor.syncFromBar();
      }
    };
    fb.onCommit = () => {
      if (this.cellEditor.active) this.cellEditor.commit({ key: 'Enter', shift: false, ctrl: false });
    };
    fb.onCancel = () => this.cellEditor.cancel();
    const onKey = (e: KeyboardEvent): void => {
      if (e.key === 'Tab' && this.cellEditor.active) {
        e.preventDefault();
        this.cellEditor.commit({ key: 'Tab', shift: e.shiftKey, ctrl: false });
      } else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey) && this.cellEditor.active) {
        e.preventDefault();
        e.stopImmediatePropagation();
        this.cellEditor.commit({ key: 'Enter', shift: false, ctrl: true });
      }
    };
    fb.input.addEventListener('keydown', onKey, true);
    fb.input.addEventListener('focus', () => {
      if (this.cellEditor.active) this.cellEditor.source = 'bar';
    });
    this.disposers.push(() => fb.input.removeEventListener('keydown', onKey, true));
    fb.setEditable(this.canEdit());
  }

  // ----- grid --------------------------------------------------------------------------------

  private wireGrid(): void {
    const view = this.view;
    const layer = view.layer;
    const el = view.el;
    this.disposers.push(view.addKeyHandler((e) => this.onGridKey(e)));
    const down = (e: PointerEvent): void => this.onPointerDownCapture(e);
    const move = (e: PointerEvent): void => this.onHover(e);
    const dbl = (e: MouseEvent): void => this.onDblClick(e);
    const ctx = (e: MouseEvent): void => this.commands.contextMenu(e);
    const copy = (e: ClipboardEvent): void => this.onCopy(e, false);
    const cut = (e: ClipboardEvent): void => this.onCopy(e, true);
    const paste = (e: ClipboardEvent): void => this.onPaste(e);
    layer.addEventListener('pointerdown', down, true);
    layer.addEventListener('pointermove', move);
    layer.addEventListener('dblclick', dbl);
    layer.addEventListener('contextmenu', ctx);
    el.addEventListener('copy', copy);
    el.addEventListener('cut', cut);
    el.addEventListener('paste', paste);
    this.disposers.push(() => {
      layer.removeEventListener('pointerdown', down, true);
      layer.removeEventListener('pointermove', move);
      layer.removeEventListener('dblclick', dbl);
      layer.removeEventListener('contextmenu', ctx);
      el.removeEventListener('copy', copy);
      el.removeEventListener('cut', cut);
      el.removeEventListener('paste', paste);
    });
  }

  private onGridKey(e: KeyboardEvent): boolean {
    const mod = e.ctrlKey || e.metaKey;
    const k = e.key;
    const edit = this.canEdit();
    if (mod && !e.altKey && (k === 'f' || k === 'F')) return this.consume(e, () => this.find.open(false));
    if (mod && !e.altKey && (k === 'h' || k === 'H') && !e.metaKey) return this.consume(e, () => this.find.open(true));
    if (k === 'Escape') {
      this.transfer.clearMarquee();
      return false;
    }
    if (!edit) return false;
    if (mod && e.shiftKey && (k === 'v' || k === 'V')) {
      this.pasteValues = true;
      return false; // let the browser fire the paste event
    }
    if (mod && e.shiftKey && (k === 'l' || k === 'L')) return this.consume(e, () => this.commands.toggleFilter());
    if (mod && !e.shiftKey && !e.altKey) {
      const lower = k.toLowerCase();
      if (lower === 'b') return this.consume(e, () => this.commands.toggleFont('b'));
      if (lower === 'i') return this.consume(e, () => this.commands.toggleFont('i'));
      if (lower === 'u') return this.consume(e, () => this.commands.toggleFont('u'));
      if (k === '5') return this.consume(e, () => this.commands.toggleFont('strike'));
      if (lower === 'd') return this.consume(e, () => this.commands.fillDirection('down'));
      if (lower === 'r') return this.consume(e, () => this.commands.fillDirection('right'));
      if (lower === 'k') return this.consume(e, () => this.commands.hyperlink());
      if (k === '+' || k === '=') return this.consume(e, () => this.commands.insertCells());
      if (k === '-') return this.consume(e, () => this.commands.deleteCells());
      if (k === ';') return this.consume(e, () => this.beginEdit(new Date().toLocaleDateString('en-US'), 'enter'));
    }
    if (k === 'F2' && e.shiftKey) return this.consume(e, () => this.extras?.editComment());
    if (k === 'F2') return this.consume(e, () => this.beginEdit(null, 'edit'));
    if (k === 'Delete' || (k === 'Backspace' && mod)) return this.consume(e, () => this.ops.clearContents(this.view.selection.ranges));
    if (k === 'Backspace') return this.consume(e, () => this.beginEdit('', 'enter'));
    // Shift+Space selects the row (handled by the grid), it does not start typing.
    if (k === ' ' && e.shiftKey) return false;
    if (k.length === 1 && (!mod || (e.ctrlKey && e.altKey)) && !e.isComposing) {
      // Typing starts the editor; the focused textarea receives this very keystroke.
      this.beginEdit('', 'enter');
      return true;
    }
    if (k === 'Process' || e.keyCode === 229) {
      // IME composition starting on the grid.
      this.beginEdit('', 'enter');
      return true;
    }
    return false;
  }

  private consume(e: KeyboardEvent, fn: () => unknown): boolean {
    e.preventDefault();
    fn();
    return true;
  }

  // ----- clipboard ---------------------------------------------------------------------------

  private onCopy(e: ClipboardEvent, cut: boolean): void {
    if (this.cellEditor.active || !e.clipboardData) return;
    if (cut && !this.canEdit()) cut = false;
    const data = this.transfer.copy(cut);
    if (!data) return;
    e.preventDefault();
    e.clipboardData.setData('text/plain', data.text);
    if (data.html) e.clipboardData.setData('text/html', data.html);
  }

  private onPaste(e: ClipboardEvent): void {
    if (this.cellEditor.active || !this.canEdit()) return;
    e.preventDefault();
    const values = this.pasteValues;
    this.pasteValues = false;
    const dt = e.clipboardData;
    this.transfer.paste({ text: dt?.getData('text/plain') ?? '', html: dt?.getData('text/html') ?? '' }, values);
  }

  // ----- pointer -----------------------------------------------------------------------------

  /** Fill-handle position check (CSS px, client coordinates). */
  private nearFillHandle(clientX: number, clientY: number): boolean {
    const view = this.view;
    const sel = view.selection;
    if (sel.ranges.length !== 1 || !this.canEdit() || this.cellEditor.active) return false;
    const r = lastRange(sel);
    if (r.r2 >= MAX_ROW || r.c2 >= MAX_COL) return false;
    const rc = view.cellRect(r.r2, r.c2);
    const box = view.el.getBoundingClientRect();
    const x = clientX - box.left;
    const y = clientY - box.top;
    return Math.abs(x - (rc.x + rc.w)) <= 5 && Math.abs(y - (rc.y + rc.h)) <= 5;
  }

  private onHover(e: PointerEvent): void {
    if (this.fillDrag) return;
    if (this.nearFillHandle(e.clientX, e.clientY)) this.view.layer.style.cursor = 'crosshair';
  }

  private onPointerDownCapture(e: PointerEvent): void {
    const view = this.view;
    closeMenus();
    const ce = this.cellEditor;
    if (ce.active) {
      const hit = view.hitTest(e.clientX, e.clientY);
      if (hit.area === 'cell' && e.button === 0 && ce.wantsPointer()) {
        e.stopPropagation();
        e.preventDefault();
        ce.pointerDown(hit.row, hit.col, e.shiftKey);
        const move = (ev: PointerEvent): void => {
          const h = view.hitTest(ev.clientX, ev.clientY);
          if (h.row >= 0 && h.col >= 0) ce.pointerMove(h.row, h.col);
        };
        const up = (): void => {
          window.removeEventListener('pointermove', move);
          window.removeEventListener('pointerup', up);
          ce.pointerUp();
        };
        window.addEventListener('pointermove', move);
        window.addEventListener('pointerup', up);
        return;
      }
      if (hit.area === 'cell' && hit.row === ce.row && hit.col === ce.col) {
        e.stopPropagation();
        return;
      }
      if (!ce.commit({ key: 'none', shift: false, ctrl: false })) {
        e.stopPropagation();
        e.preventDefault();
        return;
      }
    }
    if (e.button === 0 && this.nearFillHandle(e.clientX, e.clientY)) {
      e.stopPropagation();
      e.preventDefault();
      this.startFillDrag(e);
      return;
    }
    if (e.button === 0 && (e.ctrlKey || e.metaKey)) {
      const hit = view.hitTest(e.clientX, e.clientY);
      if (hit.area === 'cell' && this.commands.followLink(hit.row, hit.col)) {
        e.stopPropagation();
        e.preventDefault();
      }
    }
  }

  private startFillDrag(e: PointerEvent): void {
    const view = this.view;
    const src = { ...lastRange(view.selection) };
    this.fillDrag = { src, dest: src, copy: e.ctrlKey || e.altKey };
    view.layer.setPointerCapture?.(e.pointerId);
    let raf = 0;
    let last = { x: e.clientX, y: e.clientY };
    const update = (): void => {
      const d = this.fillDrag;
      if (!d) return;
      const h = view.hitTest(last.x, last.y);
      if (h.row < 0 || h.col < 0) return;
      d.dest = fillTarget(d.src, h.row, h.col);
      view.extra = [{ range: d.dest, color: '#5f6368', dashed: true }];
      view.requestRender();
    };
    const auto = (): void => {
      raf = 0;
      const box = view.el.getBoundingClientRect();
      const dy = last.y > box.bottom - 8 ? 24 : last.y < box.top + 30 ? -24 : 0;
      const dx = last.x > box.right - 8 ? 24 : last.x < box.left + 40 ? -24 : 0;
      if (dx || dy) {
        view.scrollByPx(dx, dy);
        update();
        raf = requestAnimationFrame(auto);
      }
    };
    const move = (ev: PointerEvent): void => {
      last = { x: ev.clientX, y: ev.clientY };
      update();
      if (!raf) raf = requestAnimationFrame(auto);
    };
    const up = (ev: PointerEvent): void => {
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
      if (raf) cancelAnimationFrame(raf);
      const d = this.fillDrag;
      this.fillDrag = null;
      view.extra = [];
      view.requestRender();
      if (d && !sameRange(d.src, d.dest)) this.transfer.fill(d.src, d.dest, d.copy || ev.ctrlKey || ev.altKey);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  }

  private onDblClick(e: MouseEvent): void {
    if (!this.canEdit()) return;
    const view = this.view;
    const sel = view.selection;
    const r = lastRange(sel);
    const rc = r.r2 < MAX_ROW && r.c2 < MAX_COL ? view.cellRect(r.r2, r.c2) : null;
    const box = view.el.getBoundingClientRect();
    if (rc && sel.ranges.length === 1 && Math.abs(e.clientX - box.left - (rc.x + rc.w)) <= 6 && Math.abs(e.clientY - box.top - (rc.y + rc.h)) <= 6) {
      this.commands.fillToAdjacent();
      return;
    }
    const hit = view.hitTest(e.clientX, e.clientY);
    if (hit.area !== 'cell') return;
    const a = sel.active;
    const m = view.nav.mergeAt(hit.row, hit.col);
    if ((m ? m.r1 : hit.row) !== (view.nav.mergeAt(a.row, a.col)?.r1 ?? a.row)) view.setSelection(moveTo(view.nav, { row: hit.row, col: hit.col }), false);
    this.beginEdit(null, 'edit');
  }
}

/** Fill-handle target: extend src along the axis the pointer moved furthest. */
export function fillTarget(src: Range, row: number, col: number): Range {
  const down = row > src.r2 ? row - src.r2 : 0;
  const up = row < src.r1 ? src.r1 - row : 0;
  const right = col > src.c2 ? col - src.c2 : 0;
  const left = col < src.c1 ? src.c1 - col : 0;
  const v = Math.max(down, up);
  const hz = Math.max(right, left);
  if (v === 0 && hz === 0) {
    // Inside: shrink along the longer side.
    if (src.r2 > src.r1 && row < src.r2) return { ...src, r2: Math.max(src.r1, row) };
    if (src.c2 > src.c1 && col < src.c2) return { ...src, c2: Math.max(src.c1, col) };
    return src;
  }
  if (v >= hz) return down ? { ...src, r2: row } : { ...src, r1: row };
  return right ? { ...src, c2: col } : { ...src, c1: col };
}

function sameRange(a: Range, b: Range): boolean {
  return a.r1 === b.r1 && a.c1 === b.c1 && a.r2 === b.r2 && a.c2 === b.c2;
}

export type { Selection };
