/**
 * XLSX editor shell: [toolbar][formula bar][grid][sheet tabs][status bar] around a SheetView,
 * implementing the OfficeEditor contract. Editing features (in-cell editor, clipboard, formatting...)
 * plug in through the public fields: wb, view, toolbar, formulaBar, tabs, status, undoManager,
 * markDirty(), refresh().
 */
import { Emitter } from '../../core/emitter';
import { Toolbar } from '../../core/toolbar';
import { UndoManager } from '../../core/undo';
import { MIME, type EditorEvents, type EditorMode, type EditorOptions, type OfficeEditor } from '../../core/types';
import { readXlsx, writeXlsx, sheetToCsv } from '../io';
import { createEmptyWorkbook, type ColProps, type RowProps, type Workbook } from '../model';
import { pxToColWidth, pxToPt } from './axis';
import { formatCell } from './cellCache';
import { FormulaBar, SheetTabs, StatusBar } from './chrome';
import { GridInteraction, autofitSize } from './interact';
import { printHtml, sheetToPrintHtml } from './print';
import { cellSelection, isSingleCell, lastRange, selectionLabel, type Selection } from './selection';
import { SheetView } from './sheetView';
import { computeStatsAsync } from './stats';
import { editText, resolveAddress } from './text';
import { XlsxEditing } from '../edit/controller';
import { popupMenu } from '../edit/menu';
import { XlsxExtras } from '../extras';
import css from './xlsx.css?inline';

function injectCss(doc: Document): void {
  if (doc.head.querySelector('style[data-snx-office="xlsx"]')) return;
  const s = doc.createElement('style');
  s.dataset['snxOffice'] = 'xlsx';
  s.textContent = css;
  doc.head.append(s);
}

const ICON = {
  zoomOut: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5"><circle cx="7" cy="7" r="4.5"/><path d="M10.5 10.5 14 14M5 7h4"/></svg>',
  zoomIn: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5"><circle cx="7" cy="7" r="4.5"/><path d="M10.5 10.5 14 14M5 7h4M7 5v4"/></svg>',
  freeze: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="2" y="2" width="12" height="12" rx="1"/><path d="M2 6h12M6 2v12"/></svg>',
  grid: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.2"><path d="M2 2h12v12H2zM2 6.5h12M2 10.5h12M6.5 2v12M10.5 2v12"/></svg>',
  print: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M4 6V2h8v4M4 12H2V6h12v6h-2M4 10h8v4H4z"/></svg>',
  csv: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M8 2v8M5 7l3 3 3-3M3 12v2h10v-2"/></svg>',
};

export class XlsxEditor implements OfficeEditor {
  readonly kind = 'xlsx' as const;
  readonly emitter = new Emitter<EditorEvents>();
  readonly undoManager = new UndoManager();
  readonly toolbar: Toolbar;
  readonly formulaBar: FormulaBar;
  readonly tabs: SheetTabs;
  readonly status: StatusBar;
  readonly view: SheetView;
  /** Root element of the editor UI inside the host. */
  readonly root: HTMLDivElement;
  readonly t: (s: string) => string;
  wb!: Workbook;
  mode: EditorMode;
  private interaction: GridInteraction;
  /** Editing layer (in-cell editor, clipboard, formatting, structure...). */
  readonly editing: XlsxEditing;
  /** Conditional formatting, drawings, comments, validation drop-downs. */
  readonly extras: XlsxExtras;
  private dirty = false;
  private cancelStats: (() => void) | null = null;
  private statsTimer: ReturnType<typeof setTimeout> | 0 = 0;
  private fileName: string;
  /** Saved selection per sheet index so switching tabs restores it. */
  private sheetSel = new Map<object, Selection>();

  constructor(readonly host: HTMLElement, options: EditorOptions) {
    injectCss(host.ownerDocument);
    this.t = options.t ?? ((s) => s);
    this.mode = options.mode ?? 'edit';
    this.fileName = options.fileName ?? 'workbook.xlsx';
    host.classList.add('snx-office', 'snx-xlsx');
    host.dataset['mode'] = this.mode;
    this.toolbar = new Toolbar(this.t);
    this.toolbar.el.dataset['testid'] = 'xlsx-toolbar';
    this.formulaBar = new FormulaBar(this.t);
    this.tabs = new SheetTabs(this.t);
    this.status = new StatusBar(this.t);
    // A placeholder workbook keeps every method safe before load().
    this.wb = createEmptyWorkbook();
    this.view = new SheetView(this.wb);
    this.interaction = new GridInteraction(this.view, {
      canEdit: () => this.mode === 'edit',
      resize: (axis, idx, size) => this.resize(axis, idx, size),
    });
    this.buildToolbar();
    if (options.hideToolbar) this.toolbar.el.style.display = 'none';
    // Own flex root: the host may be display:block (the custom element sets it inline).
    this.root = host.ownerDocument.createElement('div');
    this.root.className = 'snx-xlsx-root';
    this.root.append(this.toolbar.el, this.formulaBar.el, this.view.el, this.tabs.el, this.status.el);
    host.replaceChildren(this.root);
    // After the root is in place: the editing layer appends panels (find, menus) to the host.
    this.editing = new XlsxEditing(this);
    this.extras = new XlsxExtras(this, options.author ?? '');
    this.editing.extras = this.extras;

    this.view.events.on('selection', () => this.syncChrome());
    this.view.events.on('zoom', ({ zoom }) => this.status.setZoom(zoom));
    this.tabs.onSelect = (i) => this.showSheet(i);
    this.status.onZoom = (z) => this.setZoom(z);
    this.formulaBar.onNavigate = (text) => this.goTo(text);
    this.view.addKeyHandler((e) => {
      const mod = e.ctrlKey || e.metaKey;
      if (mod && !e.altKey && (e.key === 'z' || e.key === 'Z') && !e.shiftKey) {
        e.preventDefault();
        this.undo();
        return true;
      }
      if (mod && !e.altKey && (e.key === 'y' || ((e.key === 'z' || e.key === 'Z') && e.shiftKey))) {
        e.preventDefault();
        this.redo();
        return true;
      }
      if (e.key === 'PageDown' && mod) return this.switchBy(1, e);
      if (e.key === 'PageUp' && mod) return this.switchBy(-1, e);
      return false;
    });
    this.setMode(this.mode);
  }

  private buildToolbar(): void {
    const t = this.toolbar;
    t.group([
      { id: 'zoomOut', label: 'Zoom out', icon: ICON.zoomOut, run: () => this.setZoom(this.view.zoom - 0.1) },
      { id: 'zoomIn', label: 'Zoom in', icon: ICON.zoomIn, run: () => this.setZoom(this.view.zoom + 0.1) },
      { id: 'freeze', label: 'Freeze panes', icon: ICON.freeze, toggle: true, run: () => this.freezeMenu() },
      { id: 'gridlines', label: 'Show gridlines', icon: ICON.grid, toggle: true, run: () => this.toggleGridlines() },
      { id: 'print', label: 'Print', icon: ICON.print, run: () => this.print() },
      { id: 'csv', label: 'Download sheet as CSV', icon: ICON.csv, run: () => void this.downloadCsv() },
    ]);
    for (const id of ['zoomOut', 'zoomIn', 'freeze', 'gridlines', 'print', 'csv']) {
      t.get(id)?.setAttribute('data-testid', `xlsx-tb-${id}`);
    }
    t.get('freeze')?.classList.add('snx-edit-only');
  }

  // ----- OfficeEditor ------------------------------------------------------------------------

  async load(data: ArrayBuffer | Uint8Array): Promise<void> {
    try {
      this.wb = readXlsx(data instanceof Uint8Array ? data : new Uint8Array(data));
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : String(cause);
      this.emitter.emit('error', { message, cause });
      throw cause;
    }
    this.view.wb = this.wb;
    this.extras.reset();
    this.sheetSel.clear();
    this.undoManager.clear();
    this.dirty = false;
    const first = this.wb.sheets[this.wb.activeSheet]?.state === 'visible' ? this.wb.activeSheet : Math.max(0, this.wb.sheets.findIndex((s) => s.state === 'visible'));
    const z = (this.wb.sheets[first]?.view.zoom ?? 100) / 100;
    if (z > 0 && z !== 1) this.view.setZoom(z);
    this.status.setZoom(this.view.zoom);
    this.showSheet(first);
    this.view.renderNow();
    this.editing.loaded();
    this.emitter.emit('ready', { kind: 'xlsx' });
  }

  async save(): Promise<Uint8Array> {
    const bytes = writeXlsx(this.wb);
    this.dirty = false;
    this.emitter.emit('save', { bytes, mime: MIME.xlsx, fileName: this.fileName });
    this.emitter.emit('change', { dirty: false });
    return bytes;
  }

  /** Save the visible sheet as a CSV file (values as displayed, UTF-8 with BOM so Excel detects it). */
  async downloadCsv(): Promise<void> {
    const csv = (await this.export('csv')) as string;
    const base = this.fileName.replace(/\.[^.]+$/, '');
    const name = `${base}-${this.view.sheet.name}.csv`.replace(/[\\/:*?"<>|]+/g, '_');
    const doc = this.host.ownerDocument;
    if (typeof URL.createObjectURL !== 'function') return;
    const url = URL.createObjectURL(new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' }));
    const a = doc.createElement('a');
    a.href = url;
    a.download = name;
    a.style.display = 'none';
    doc.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  async export(format: string): Promise<Uint8Array | string> {
    if (format === 'csv') {
      const sheet = this.view.sheet;
      return sheetToCsv(sheet, { format: (_v, r, c) => formatCell(sheet, r, c, this.wb.date1904).text });
    }
    if (format === 'html') return sheetToPrintHtml(this.wb, this.view.sheet, null, this.view.sheet.name);
    if (format === 'xlsx') return this.save();
    throw new Error(`Export to ${format} is not supported`);
  }

  setMode(mode: EditorMode): void {
    this.mode = mode;
    this.host.dataset['mode'] = mode;
    this.view.fillHandle = mode === 'edit';
    this.editing?.setMode();
    this.view.requestRender();
  }

  isDirty(): boolean {
    return this.dirty;
  }

  undo(): void {
    if (this.mode !== 'edit') return;
    if (this.editing.cellEditor.active) this.editing.cellEditor.cancel();
    if (this.undoManager.undo()) this.afterChange();
  }

  redo(): void {
    if (this.mode !== 'edit') return;
    if (this.editing.cellEditor.active) this.editing.cellEditor.cancel();
    if (this.undoManager.redo()) this.afterChange();
  }

  print(): void {
    const sel = this.view.selection;
    const r = lastRange(sel);
    const useSel = sel.ranges.length === 1 && !isSingleCell(r) && r.r2 - r.r1 < 100000 && r.c2 - r.c1 < 1000;
    printHtml(this.host.ownerDocument, sheetToPrintHtml(this.wb, this.view.sheet, useSel ? r : null, this.fileName));
  }

  setZoom(zoom: number): void {
    this.view.setZoom(zoom);
    this.status.setZoom(this.view.zoom);
  }

  getZoom(): number {
    return this.view.zoom;
  }

  /** Count matches of `query` in the active sheet's displayed values and select the first one after the active cell. */
  find(query: string, opts: { caseSensitive?: boolean; wholeWord?: boolean } = {}): number {
    if (!query) return 0;
    const sheet = this.view.sheet;
    const q = opts.caseSensitive ? query : query.toLowerCase();
    const a = this.view.selection.active;
    let count = 0;
    const found: { first: { row: number; col: number } | null; after: { row: number; col: number } | null } = { first: null, after: null };
    const re = opts.wholeWord ? new RegExp(`(^|\\W)${q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}($|\\W)`, opts.caseSensitive ? '' : 'i') : null;
    sheet.forEachCell((r, c) => {
      const v = sheet.getValue(r, c);
      if (v === null) return;
      let text = typeof v === 'string' ? v : this.view.displayText(r, c);
      if (!opts.caseSensitive) text = text.toLowerCase();
      if (re ? !re.test(text) : !text.includes(q)) return;
      count++;
      found.first ??= { row: r, col: c };
      if (!found.after && (r > a.row || (r === a.row && c > a.col))) found.after = { row: r, col: c };
    });
    const hit = found.after ?? found.first;
    if (hit) this.view.setSelection(cellSelection(hit.row, hit.col));
    return count;
  }

  destroy(): void {
    this.extras.destroy();
    this.editing.destroy();
    this.cancelStats?.();
    if (this.statsTimer) clearTimeout(this.statsTimer);
    this.interaction.destroy();
    this.view.destroy();
    this.emitter.clear();
    this.host.replaceChildren();
    this.host.classList.remove('snx-xlsx');
  }

  on<K extends keyof EditorEvents>(type: K, fn: (e: EditorEvents[K]) => void): () => void {
    return this.emitter.on(type, fn);
  }

  // ----- shell behaviour ---------------------------------------------------------------------

  /** Mark the document modified (editing modules call this after every mutation; emits 'change'). */
  markDirty(): void {
    this.dirty = true;
    this.emitter.emit('change', { dirty: true });
  }

  /** Re-sync chrome and grid after model changes made outside the view. */
  refresh(): void {
    this.view.invalidateLayout();
    this.tabs.render(this.wb, this.wb.activeSheet);
    this.syncChrome();
  }

  private afterChange(): void {
    // Undo commands invalidate exactly what they touched; only the chrome needs a refresh here.
    this.markDirty();
    this.tabs.render(this.wb, this.wb.activeSheet);
    this.syncChrome();
  }

  showSheet(index: number): void {
    const s = this.wb.sheets[index];
    if (!s) return;
    if (this.view.sheet && this.view.sheet !== s) this.sheetSel.set(this.view.sheet, this.view.selection);
    if (s.kind !== 'worksheet') {
      this.status.setInfo(this.t('This sheet type cannot be displayed.'));
    }
    this.wb.activeSheet = index;
    this.view.setSheet(s, this.sheetSel.get(s));
    this.extras?.sheetShown();
    this.tabs.render(this.wb, index);
    this.syncFreeze();
    this.toolbar.setActive('gridlines', s.view.showGridLines);
    this.editing?.filterUi.invalidate();
  }

  /** Reflect the frozen-pane state on the toolbar. */
  syncFreeze(): void {
    const v = this.view.sheet?.view;
    this.toolbar.setActive('freeze', !!v && (v.frozenRows > 0 || v.frozenCols > 0));
  }

  private freezeMenu(): void {
    if (this.mode !== 'edit') return;
    const b = this.toolbar.get('freeze')!;
    const r = b.getBoundingClientRect();
    const c = this.editing.commands;
    const v = this.view.sheet.view;
    const frozen = v.frozenRows > 0 || v.frozenCols > 0;
    popupMenu(this.host, r.left, r.bottom + 2, [
      { id: 'panes', label: 'Freeze panes at selection', run: () => c.freeze('panes') },
      { id: 'row', label: 'Freeze top row', run: () => c.freeze('row') },
      { id: 'col', label: 'Freeze first column', run: () => c.freeze('col') },
      { id: 'none', label: 'Unfreeze panes', disabled: !frozen, run: () => c.freeze('none') },
    ], this.t, 'xlsx-freeze-menu');
  }

  private switchBy(d: number, e: KeyboardEvent): boolean {
    e.preventDefault();
    const n = this.wb.sheets.length;
    for (let i = this.wb.activeSheet + d; i >= 0 && i < n; i += d) {
      if (this.wb.sheets[i]!.state === 'visible') {
        this.showSheet(i);
        break;
      }
    }
    return true;
  }

  goTo(text: string): boolean {
    const hit = resolveAddress(this.wb, this.wb.activeSheet, text);
    if (!hit) return false;
    if (hit.sheet !== this.wb.activeSheet) this.showSheet(hit.sheet);
    const r = hit.range;
    const sel: Selection = { ranges: [r], active: { row: r.r1, col: r.c1 }, anchor: { row: r.r1, col: r.c1 } };
    this.view.setSelection(sel);
    this.view.scrollToCell(r.r1, r.c1);
    this.view.focus();
    return true;
  }

  /** Formula bar, statistics and selection event for the current selection. */
  syncChrome(): void {
    const sel = this.view.selection;
    const sheet = this.view.sheet;
    if (!sheet) return;
    const a = sel.active;
    // while a cell is being edited the bar keeps the edited text (it may point at another sheet)
    const ce = this.editing?.cellEditor;
    this.formulaBar.show(selectionLabel(sel), ce?.active ? ce.text : editText(sheet, a.row, a.col, this.wb.date1904));
    this.updateStats(sel);
    this.emitter.emit('selectionchange', { sheet: sheet.name, ...a, ranges: sel.ranges });
  }

  private updateStats(sel: Selection): void {
    this.cancelStats?.();
    this.cancelStats = null;
    if (this.statsTimer) clearTimeout(this.statsTimer);
    this.statsTimer = 0;
    if (sel.ranges.length === 1 && isSingleCell(sel.ranges[0]!)) {
      this.status.setStats(null);
      return;
    }
    const sheet = this.view.sheet;
    const fmt = sheet.ctx.styles.resolve(sheet.getStyle(sel.active.row, sel.active.col)).numFmt;
    const hidden = sheet.rows.size ? (r: number) => this.view.rows.size(r) <= 0 : null;
    // Debounce while dragging; tiny selections are instant anyway.
    this.statsTimer = setTimeout(() => {
      this.statsTimer = 0;
      let pending = true;
      this.cancelStats = computeStatsAsync(sheet, sel.ranges, hidden, (s) => {
        pending = false;
        this.status.setStats(s, fmt);
      });
      if (pending) this.status.setStats('pending');
    }, 30);
  }

  private resize(axis: 'row' | 'col', indices: number[], size: number | 'auto'): void {
    if (this.mode !== 'edit') return;
    const sheet = this.view.sheet;
    const props = axis === 'col' ? sheet.cols : sheet.rows;
    const before = indices.map((i) => props.get(i));
    const after = indices.map((i) => {
      const px = size === 'auto' ? autofitSize(this.view, axis, i) : size;
      if (axis === 'col') {
        const p: Partial<ColProps> = px <= 0 ? { hidden: true } : { width: pxToColWidth(px), customWidth: true, hidden: undefined };
        return { ...(sheet.cols.get(i) ?? {}), ...p } as ColProps;
      }
      const p: Partial<RowProps> = px <= 0 ? { hidden: true } : { ht: pxToPt(px), customHeight: size !== 'auto', hidden: undefined };
      return { ...(sheet.rows.get(i) ?? {}), ...p } as RowProps;
    });
    const apply = (vals: (ColProps | RowProps | undefined)[]): void => {
      indices.forEach((i, k) => {
        const v = vals[k];
        const clean = v ? (Object.fromEntries(Object.entries(v).filter(([, x]) => x !== undefined)) as ColProps & RowProps) : undefined;
        (props as typeof sheet.cols).replace(i, clean);
      });
      sheet.touch();
      this.view.invalidateLayout();
    };
    apply(after);
    this.undoManager.push({ undo: () => apply(before), redo: () => apply(after), label: 'Resize' });
    this.markDirty();
  }

  private toggleGridlines(): void {
    const sheet = this.view.sheet;
    sheet.view.showGridLines = !sheet.view.showGridLines;
    this.toolbar.setActive('gridlines', sheet.view.showGridLines);
    if (this.mode === 'edit') {
      sheet.touch();
      this.markDirty();
    }
    this.view.invalidateLayout();
  }
}

export function createXlsxEditor(host: HTMLElement, options: EditorOptions): OfficeEditor {
  return new XlsxEditor(host, options);
}
