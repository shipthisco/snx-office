/**
 * User commands shared by the ribbon, keyboard shortcuts and context menus: formatting toggles,
 * number formats, borders, merges, insert/delete, hide/unhide, sort/filter, fill down/right,
 * hyperlinks, format painter, freeze panes and sheet visibility.
 */
import { MAX_COL, MAX_ROW, type BorderStyle, type Range, type StylePatch } from '../model';
import { isWholeCols, isWholeRows, lastRange, selectionBounds } from '../view/selection';
import type { XlsxEditing } from './controller';
import { Ribbon, type RibbonActions } from './ribbon';
import { changeDecimals, deriver, type BorderPreset } from './formats';
import { currentRegion, detectHeader, filterState } from './sortFilter';
import { confirmDeleteSheet, popupMenu, promptDialog, type MenuEntry } from './menu';
import { axisExtra } from './ops';

export class Commands implements RibbonActions {
  readonly ribbon: Ribbon | null;
  private painterXf: number | null = null;
  private painterSticky = false;

  constructor(private c: XlsxEditing) {
    const ed = c.ed;
    this.ribbon = new Ribbon(ed.toolbar, ed.t, this);
    ed.view.events.on('selection', () => this.reflect());
    ed.view.layer.addEventListener('pointerup', () => this.applyPainter());
  }

  host(): HTMLElement {
    return this.c.ed.host;
  }

  private get sel(): Range[] {
    return this.c.view.selection.ranges;
  }

  private get t(): (s: string) => string {
    return this.c.ed.t;
  }

  /** Update toggle states from the active cell (cheap). */
  reflect(): void {
    const v = this.c.view;
    if (!v.sheet || !this.ribbon) return;
    const a = v.selection.active;
    const st = this.c.wb.styles.resolve(v.sheet.getStyle(a.row, a.col));
    this.ribbon.reflect({ font: st.font, numFmt: st.numFmt, h: st.alignment.horizontal, v: st.alignment.vertical, wrap: st.alignment.wrapText }, !!v.sheet.autoFilter, this.painterXf !== null);
  }

  private activeStyle(): ReturnType<XlsxEditing['wb']['styles']['resolve']> {
    const v = this.c.view;
    const a = v.selection.active;
    return this.c.wb.styles.resolve(v.sheet.getStyle(a.row, a.col));
  }

  private patch(p: StylePatch, label = 'Format cells', mergeKey?: string): void {
    this.c.ops.applyPatch(this.sel, p, label, mergeKey);
    this.reflect();
  }

  // ----- RibbonActions -----------------------------------------------------------------------

  undo(): void {
    this.c.ed.undo();
  }
  redo(): void {
    this.c.ed.redo();
  }

  painter(sticky: boolean): void {
    if (this.painterXf !== null && !sticky) {
      this.painterXf = null;
      this.reflect();
      return;
    }
    const v = this.c.view;
    const a = v.selection.active;
    this.painterXf = v.sheet.getStyle(a.row, a.col);
    this.painterSticky = sticky;
    this.c.message('Select the cells to apply the format to.');
    this.reflect();
  }

  private applyPainter(): void {
    const xf = this.painterXf;
    if (xf === null) return;
    // Wait for the selection change caused by this click to land.
    setTimeout(() => {
      if (this.painterXf === null) return;
      this.c.ops.formatCells(this.sel, () => xf, 'Format painter');
      if (!this.painterSticky) this.painterXf = null;
      this.reflect();
    }, 0);
  }

  clearFormats(): void {
    this.c.ops.clearFormats(this.sel);
    this.reflect();
  }

  font(p: { name?: string; sz?: number; b?: boolean; i?: boolean; u?: boolean; strike?: boolean; color?: string | null }): void {
    const f: NonNullable<StylePatch['font']> = {};
    if (p.name !== undefined) {
      f.name = p.name;
      f.scheme = undefined;
    }
    if (p.sz !== undefined) f.sz = p.sz;
    if (p.b !== undefined) f.b = p.b || undefined;
    if (p.i !== undefined) f.i = p.i || undefined;
    if (p.u !== undefined) f.u = p.u ? 'single' : undefined;
    if (p.strike !== undefined) f.strike = p.strike || undefined;
    if (p.color !== undefined) f.color = p.color ? { rgb: 'FF' + p.color } : { theme: 1 };
    this.patch({ font: f }, 'Font', p.color !== undefined ? 'font-color' : undefined);
  }

  toggleFont(k: 'b' | 'i' | 'u' | 'strike'): void {
    const f = this.activeStyle().font;
    const on = k === 'u' ? !!f.u && f.u !== 'none' : !!f[k];
    this.font({ [k]: !on });
  }

  fill(color: string | null): void {
    this.patch({ fill: color ? { patternType: 'solid', fg: { rgb: 'FF' + color }, bg: { indexed: 64 } } : null }, 'Fill color', 'fill-color');
  }

  borders(preset: BorderPreset, style: BorderStyle, color: string): void {
    this.c.ops.setBorders(this.sel, preset, { style, color: { rgb: 'FF' + color } });
  }

  align(h: 'left' | 'center' | 'right' | null, v?: 'top' | 'center' | 'bottom'): void {
    if (v) this.patch({ alignment: { vertical: v === 'bottom' ? undefined : v } }, 'Align');
    else this.patch({ alignment: { horizontal: h ?? undefined } }, 'Align');
  }

  wrap(): void {
    const on = !!this.activeStyle().alignment.wrapText;
    this.patch({ alignment: { wrapText: on ? undefined : true } }, 'Wrap text');
  }

  merge(kind: 'center' | 'across' | 'merge' | 'unmerge'): void {
    const ops = this.c.ops;
    if (kind === 'unmerge') ops.unmerge(this.sel);
    else if (kind === 'across') {
      const rows: Range[] = [];
      for (const r of this.sel) for (let i = r.r1; i <= Math.min(r.r2, r.r1 + 9999); i++) rows.push({ r1: i, c1: r.c1, r2: i, c2: r.c2 });
      ops.merge(rows, false);
    } else ops.merge(this.sel, kind === 'center');
    this.reflect();
  }

  async numFmt(code: string): Promise<void> {
    if (code === 'custom') {
      const cur = this.activeStyle().numFmt;
      const v = await promptDialog(this.host(), this.t, 'Custom number format', 'Format code', cur, 'xlsx-numfmt-dialog');
      this.reflect();
      if (v === null || !v.trim()) return;
      code = v.trim();
    }
    this.patch({ numFmt: code }, 'Number format');
  }

  decimals(delta: number): void {
    const v = this.c.view;
    const a = v.selection.active;
    const val = v.sheet.getValue(a.row, a.col);
    const code = changeDecimals(this.activeStyle().numFmt, delta, typeof val === 'number' ? val : null);
    this.patch({ numFmt: code }, 'Number format');
  }

  insert(what: 'rowAbove' | 'rowBelow' | 'colLeft' | 'colRight' | 'sheet'): void {
    const st = this.c.structure;
    if (what === 'sheet') {
      const s = st.addSheet(this.c.wb.activeSheet + 1);
      if (s) this.c.ed.showSheet(this.c.wb.sheets.indexOf(s));
      return;
    }
    const b = selectionBounds(this.c.view.selection);
    if (what === 'rowAbove') st.insert('row', b.r1, Math.min(b.r2 - b.r1 + 1, 10000));
    else if (what === 'rowBelow') st.insert('row', b.r2 + 1, Math.min(b.r2 - b.r1 + 1, 10000));
    else if (what === 'colLeft') st.insert('col', b.c1, Math.min(b.c2 - b.c1 + 1, 1000));
    else st.insert('col', b.c2 + 1, Math.min(b.c2 - b.c1 + 1, 1000));
  }

  remove(what: 'rows' | 'cols' | 'sheet'): void {
    const st = this.c.structure;
    if (what === 'sheet') {
      const wb = this.c.wb;
      const sheet = wb.sheets[wb.activeSheet];
      if (!sheet) return;
      void confirmDeleteSheet(this.host(), this.c.ed.t, sheet).then((ok) => {
        const at = wb.sheets.indexOf(sheet);
        if (ok && at >= 0 && st.deleteSheet(at)) this.c.ed.showSheet(wb.activeSheet);
      });
      return;
    }
    const b = selectionBounds(this.c.view.selection);
    if (what === 'rows') st.remove('row', b.r1, Math.min(b.r2, MAX_ROW) - b.r1 + 1);
    else st.remove('col', b.c1, Math.min(b.c2, MAX_COL) - b.c1 + 1);
  }

  /** Ctrl+'+': insert whole rows/cols for a row/col selection, else rows. */
  insertCells(): void {
    const r = lastRange(this.c.view.selection);
    this.insert(isWholeCols(r) && !isWholeRows(r) ? 'colLeft' : 'rowAbove');
  }

  deleteCells(): void {
    const r = lastRange(this.c.view.selection);
    this.remove(isWholeCols(r) && !isWholeRows(r) ? 'cols' : 'rows');
  }

  /** The range a sort/filter acts on: the selection, or the current region around a single cell. */
  private dataRange(): Range | null {
    const v = this.c.view;
    const sheet = v.sheet;
    const r = lastRange(v.selection);
    let out: Range;
    if (r.r1 === r.r2 && r.c1 === r.c2) out = currentRegion(sheet, r.r1, r.c1);
    else out = { r1: r.r1, c1: r.c1, r2: Math.min(r.r2, Math.max(r.r1, sheet.cells.maxRow)), c2: Math.min(r.c2, Math.max(r.c1, sheet.cells.maxCol)) };
    if (out.r1 === out.r2 && out.c1 === out.c2 && sheet.cells.type(out.r1, out.c1) <= 1) {
      this.c.message('Select a cell in a range of data first.');
      return null;
    }
    return out;
  }

  sort(asc: boolean): void {
    const v = this.c.view;
    const af = filterState(v.sheet);
    const a = v.selection.active;
    const range = af && a.row >= af.range.r1 && a.row <= af.range.r2 && a.col >= af.range.c1 && a.col <= af.range.c2 ? af.range : this.dataRange();
    if (!range) return;
    const header = af?.range === range || detectHeader(v.sheet, range);
    this.c.sortFilter.sort(range, [{ col: Math.min(Math.max(a.col, range.c1), range.c2), asc }], header);
  }

  filter(): void {
    this.toggleFilter();
  }

  toggleFilter(): void {
    const v = this.c.view;
    if (v.sheet.autoFilter) this.c.sortFilter.toggleFilter(null);
    else {
      const r = this.dataRange();
      if (r) this.c.sortFilter.toggleFilter(r);
    }
    this.c.filterUi.invalidate();
    this.reflect();
  }

  find(replace: boolean): void {
    this.c.find.open(replace);
  }

  freeze(kind: 'panes' | 'row' | 'col' | 'none'): void {
    const a = this.c.view.selection.active;
    const st = this.c.structure;
    if (kind === 'none') st.freeze(0, 0);
    else if (kind === 'row') st.freeze(1, 0);
    else if (kind === 'col') st.freeze(0, 1);
    else st.freeze(a.row, a.col);
    this.c.ed.syncFreeze();
  }

  // ----- fill ---------------------------------------------------------------------------------

  /** Ctrl+D / Ctrl+R: copy the first row/column of the selection over the rest (or from above/left). */
  fillDirection(dir: 'down' | 'right'): void {
    const r = lastRange(this.c.view.selection);
    const tr = this.c.transfer;
    if (dir === 'down') {
      if (r.r1 === r.r2) {
        if (r.r1 > 0) tr.fill({ ...r, r1: r.r1 - 1, r2: r.r1 - 1 }, { ...r, r1: r.r1 - 1 }, true);
      } else tr.fill({ ...r, r2: r.r1 }, { ...r, r2: Math.min(r.r2, Math.max(r.r1, this.c.view.sheet.cells.maxRow)) }, true);
    } else if (r.c1 === r.c2) {
      if (r.c1 > 0) tr.fill({ ...r, c1: r.c1 - 1, c2: r.c1 - 1 }, { ...r, c1: r.c1 - 1 }, true);
    } else tr.fill({ ...r, c2: r.c1 }, { ...r, c2: Math.min(r.c2, Math.max(r.c1, this.c.view.sheet.cells.maxCol)) }, true);
  }

  /** Double-click on the fill handle: fill down as far as the neighbouring column has data. */
  fillToAdjacent(): void {
    const v = this.c.view;
    const s = v.sheet;
    const r = lastRange(v.selection);
    let end = r.r2;
    for (const c of [r.c1 - 1, r.c2 + 1]) {
      if (c < 0) continue;
      let k = r.r2 + 1;
      while (k <= s.cells.maxRow && s.cells.type(k, c) > 1) k++;
      end = Math.max(end, k - 1);
    }
    if (end > r.r2) this.c.transfer.fill(r, { ...r, r2: end });
  }

  // ----- hyperlinks ---------------------------------------------------------------------------

  async hyperlink(): Promise<void> {
    const v = this.c.view;
    const sheet = v.sheet;
    const a = v.selection.active;
    const cur = sheet.hyperlinks.find((h) => a.row >= h.ref.r1 && a.row <= h.ref.r2 && a.col >= h.ref.c1 && a.col <= h.ref.c2);
    const url = await promptDialog(this.host(), this.t, 'Insert link', 'Address', cur?.target ?? cur?.location ?? 'https://', 'xlsx-link-dialog');
    v.focus();
    if (url === null) return;
    const ref = { r1: a.row, c1: a.col, r2: a.row, c2: a.col };
    const extra = { save: () => sheet.hyperlinks, load: (s: unknown) => (sheet.hyperlinks = s as typeof sheet.hyperlinks) };
    const styles = this.c.wb.styles;
    this.c.ops.region(sheet, [ref], { label: 'Link', extra: [extra] }, () => {
      const rest = sheet.hyperlinks.filter((h) => h !== cur);
      const text = url.trim();
      if (text && text !== 'https://') {
        const internal = /^#|^[^:/]+![A-Z$]+\d/i.test(text);
        rest.push(internal ? { ref, location: text.replace(/^#/, '') } : { ref, target: text });
        if (sheet.getValue(a.row, a.col) === null) sheet.setValue(a.row, a.col, text);
        sheet.setStyle(a.row, a.col, deriver(styles, { font: { color: { theme: 10 }, u: 'single' } })(sheet.getStyle(a.row, a.col)));
      }
      sheet.hyperlinks = rest;
    });
  }

  /** Ctrl+click: open the link at a cell. Returns true when there was one. */
  followLink(row: number, col: number): boolean {
    const v = this.c.view;
    const h = v.sheet.hyperlinks.find((x) => row >= x.ref.r1 && row <= x.ref.r2 && col >= x.ref.c1 && col <= x.ref.c2);
    if (!h) return false;
    if (h.target && /^(https?:|mailto:)/i.test(h.target)) window.open(h.target, '_blank', 'noopener');
    else if (h.location) this.c.ed.goTo(h.location);
    return true;
  }

  // ----- hide / sheets ------------------------------------------------------------------------

  setSheetHidden(index: number, hidden: boolean): void {
    const wb = this.c.wb;
    const sheet = wb.sheets[index];
    if (!sheet || !this.c.canEdit()) return;
    if (hidden && wb.sheets.filter((s) => s.state === 'visible').length <= 1) {
      this.c.message('A workbook must contain at least one visible sheet.');
      return;
    }
    const before = sheet.state;
    const apply = (state: typeof before): void => {
      sheet.state = state;
      wb.structureDirty = true;
      const i = wb.sheets.indexOf(sheet);
      if (state !== 'visible' && wb.activeSheet === i) wb.activeSheet = wb.sheets.findIndex((s) => s.state === 'visible');
      if (state === 'visible') wb.activeSheet = i;
      this.c.ed.showSheet(wb.activeSheet);
      this.c.changed();
    };
    const next = hidden ? 'hidden' : 'visible';
    apply(next);
    this.c.undo.push({ label: hidden ? 'Hide sheet' : 'Unhide sheet', undo: () => apply(before), redo: () => apply(next) });
  }

  // ----- context menu -------------------------------------------------------------------------

  contextMenu(e: MouseEvent): void {
    e.preventDefault();
    const c = this.c;
    const v = c.view;
    const hit = v.hitTest(e.clientX, e.clientY);
    const edit = c.canEdit();
    const r = lastRange(v.selection);
    const rows = isWholeRows(r) || hit.area === 'rowHeader';
    const cols = (isWholeCols(r) && !isWholeRows(r)) || hit.area === 'colHeader';
    const nR = Math.min(r.r2, MAX_ROW) - r.r1 + 1;
    const nC = Math.min(r.c2, MAX_COL) - r.c1 + 1;
    const clip = c.transfer;
    const items: MenuEntry[] = [
      { id: 'cut', label: 'Cut', shortcut: 'Ctrl+X', disabled: !edit, run: () => document.execCommand('cut') || clip.copy(true) },
      { id: 'copy', label: 'Copy', shortcut: 'Ctrl+C', run: () => this.copyToClipboard() },
      { id: 'paste', label: 'Paste', shortcut: 'Ctrl+V', disabled: !edit, run: () => void this.pasteFromClipboard(false) },
      { id: 'pasteValues', label: 'Paste values only', shortcut: 'Ctrl+Shift+V', disabled: !edit, run: () => void this.pasteFromClipboard(true) },
      'sep',
    ];
    if (rows) {
      items.push(
        { id: 'insertRows', label: nR > 1 ? `Insert ${nR} rows above` : 'Insert row above', disabled: !edit, run: () => this.insert('rowAbove') },
        { id: 'insertRowsBelow', label: 'Insert row below', disabled: !edit, run: () => this.insert('rowBelow') },
        { id: 'deleteRows', label: nR > 1 ? `Delete ${nR} rows` : 'Delete row', disabled: !edit, run: () => this.remove('rows') },
        { id: 'hideRows', label: 'Hide rows', disabled: !edit, run: () => c.structure.setHidden('row', r.r1, Math.min(r.r2, MAX_ROW), true) },
        { id: 'unhideRows', label: 'Unhide rows', disabled: !edit, run: () => c.structure.setHidden('row', Math.max(0, r.r1 - 1), Math.min(r.r2 + 1, MAX_ROW), false) },
        { id: 'rowHeight', label: 'Row height…', disabled: !edit, run: () => void this.sizeDialog('row', r) },
      );
    } else if (cols) {
      items.push(
        { id: 'insertCols', label: nC > 1 ? `Insert ${nC} columns left` : 'Insert column left', disabled: !edit, run: () => this.insert('colLeft') },
        { id: 'insertColsRight', label: 'Insert column right', disabled: !edit, run: () => this.insert('colRight') },
        { id: 'deleteCols', label: nC > 1 ? `Delete ${nC} columns` : 'Delete column', disabled: !edit, run: () => this.remove('cols') },
        { id: 'hideCols', label: 'Hide columns', disabled: !edit, run: () => c.structure.setHidden('col', r.c1, Math.min(r.c2, MAX_COL), true) },
        { id: 'unhideCols', label: 'Unhide columns', disabled: !edit, run: () => c.structure.setHidden('col', Math.max(0, r.c1 - 1), Math.min(r.c2 + 1, MAX_COL), false) },
        { id: 'colWidth', label: 'Column width…', disabled: !edit, run: () => void this.sizeDialog('col', r) },
      );
    } else {
      items.push(
        { id: 'insertRow', label: 'Insert row above', disabled: !edit, run: () => this.insert('rowAbove') },
        { id: 'insertCol', label: 'Insert column left', disabled: !edit, run: () => this.insert('colLeft') },
        { id: 'deleteRow', label: 'Delete row', disabled: !edit, run: () => this.remove('rows') },
        { id: 'deleteCol', label: 'Delete column', disabled: !edit, run: () => this.remove('cols') },
      );
    }
    items.push(
      'sep',
      { id: 'clear', label: 'Clear contents', shortcut: 'Delete', disabled: !edit, run: () => c.ops.clearContents(this.sel) },
      { id: 'clearFormats', label: 'Clear formats', disabled: !edit, run: () => this.clearFormats() },
      'sep',
      { id: 'sortAsc', label: 'Sort A to Z', disabled: !edit, run: () => this.sort(true) },
      { id: 'sortDesc', label: 'Sort Z to A', disabled: !edit, run: () => this.sort(false) },
      { id: 'filter', label: v.sheet.autoFilter ? 'Remove filter' : 'Filter', disabled: !edit, run: () => this.toggleFilter() },
      'sep',
      { id: 'link', label: 'Link…', shortcut: 'Ctrl+K', disabled: !edit, run: () => void this.hyperlink() },
      ...(c.extras ? c.extras.menuItems(v.selection.active.row, v.selection.active.col, edit) : []),
      { id: 'merge', label: v.sheet.merges.intersecting(r).length ? 'Unmerge cells' : 'Merge cells', disabled: !edit, run: () => this.merge(v.sheet.merges.intersecting(r).length ? 'unmerge' : 'center') },
      { id: 'freeze', label: v.sheet.view.frozenRows || v.sheet.view.frozenCols ? 'Unfreeze panes' : 'Freeze panes', disabled: !edit, run: () => this.freeze(v.sheet.view.frozenRows || v.sheet.view.frozenCols ? 'none' : 'panes') },
    );
    popupMenu(this.host(), e.clientX, e.clientY, items, this.t, 'xlsx-context-menu');
  }

  private copyToClipboard(): void {
    const data = this.c.transfer.copy(false);
    if (!data) return;
    const nav = navigator.clipboard;
    if (nav && typeof nav.write === 'function' && typeof ClipboardItem !== 'undefined') {
      const item: Record<string, Blob> = { 'text/plain': new Blob([data.text], { type: 'text/plain' }) };
      if (data.html) item['text/html'] = new Blob([data.html], { type: 'text/html' });
      nav.write([new ClipboardItem(item)]).catch(() => nav.writeText?.(data.text));
    } else nav?.writeText?.(data.text);
  }

  private async pasteFromClipboard(values: boolean): Promise<void> {
    const tr = this.c.transfer;
    const nav = navigator.clipboard;
    let html = '';
    let text = '';
    try {
      if (nav && typeof nav.read === 'function') {
        for (const it of await nav.read()) {
          if (it.types.includes('text/html')) html = await (await it.getType('text/html')).text();
          if (it.types.includes('text/plain')) text = await (await it.getType('text/plain')).text();
        }
      } else if (nav) text = await nav.readText();
    } catch {
      // Permission denied: fall back to what we copied ourselves.
    }
    if (!html && !text && !tr.internal) {
      this.c.message('Use Ctrl+V to paste from the clipboard.');
      return;
    }
    tr.paste(html || text ? { html, text } : {}, values);
  }

  private async sizeDialog(axis: 'row' | 'col', r: Range): Promise<void> {
    const v = this.c.view;
    const sheet = v.sheet;
    const isRow = axis === 'row';
    const cur = isRow ? (sheet.rows.get(r.r1)?.ht ?? sheet.defaultRowHeight) : (sheet.cols.get(r.c1)?.width ?? sheet.defaultColWidth);
    const val = await promptDialog(this.host(), this.t, isRow ? 'Row height' : 'Column width', isRow ? 'Height (points)' : 'Width (characters)', String(Math.round(cur * 100) / 100), 'xlsx-size-dialog');
    v.focus();
    const n = val === null ? NaN : Number(val);
    if (!Number.isFinite(n) || n < 0 || n > (isRow ? 409 : 255)) return;
    const lo = isRow ? r.r1 : r.c1;
    const hi = Math.min(isRow ? r.r2 : r.c2, lo + 100000);
    const props = isRow ? sheet.rows : sheet.cols;
    this.c.ops.region(sheet, [], { label: 'Resize', values: false, layout: true, extra: [axisExtra(props as typeof sheet.rows, lo, hi)] }, () => {
      for (let i = lo; i <= hi; i++) {
        if (isRow) sheet.rows.set(i, n === 0 ? { hidden: true } : { ht: n, customHeight: true, hidden: undefined });
        else sheet.cols.set(i, n === 0 ? { hidden: true } : { width: n, customWidth: true, hidden: undefined });
      }
    });
  }
}
