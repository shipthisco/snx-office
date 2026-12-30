/**
 * Table editing UI: the context menu (rows, columns, merge/split, delete; clipboard), the insert-table grid picker
 * and column resizing by dragging vertical borders.
 */
import type { DocxDocument, EditResult, ParaProps, Table, TableCell } from '../model';
import {
  Tx, cellGridStarts, cellOfParagraph, deleteColumn, deleteRow, deleteTable, emptyParagraph, getTable, insertColumn,
  insertRow, mergeCellsInRow, newId,
} from '../model';
import type { PageLayout } from '../layout';
import * as A from './actions';
import type { DocxEditor } from './editor';
import { isCollapsed } from './commands';

/** Split a horizontally merged cell back into single grid columns (content stays in the first). */
export function splitCell(doc: DocxDocument, tableId: string, rowIndex: number, cellIndex: number): EditResult {
  const t = getTable(doc, tableId);
  const row = t.rows[rowIndex];
  const cell = row?.cells[cellIndex];
  const tx = new Tx(doc);
  const span = cell?.props.gridSpan ?? 1;
  if (!cell || span < 2) return tx.done();
  const g = cellGridStarts(row)[cellIndex];
  const { gridSpan: _span, ...rest } = cell.props;
  const first = cell.blocks[0];
  const pp: ParaProps = first && first.type === 'p' ? first.props : {};
  const cells: TableCell[] = [{ ...cell, props: { ...rest, w: { w: t.grid[g] ?? 1000, type: 'dxa' } } }];
  for (let k = 1; k < span; k++) cells.push({ id: newId('c'), props: { ...rest, w: { w: t.grid[g + k] ?? 1000, type: 'dxa' } }, blocks: [emptyParagraph(pp)] });
  const rows = t.rows.slice();
  rows[rowIndex] = { ...row, cells: [...row.cells.slice(0, cellIndex), ...cells, ...row.cells.slice(cellIndex + 1)] };
  tx.apply({ op: 'setTableRows', table: t.id, grid: t.grid, rows });
  return tx.done({ para: cell.blocks[0]?.id ?? '', offset: 0 });
}

/** Move the border after grid column `boundary - 1` by `dTw` twips. */
export function resizeColumn(doc: DocxDocument, tableId: string, boundary: number, dTw: number): EditResult {
  const t = getTable(doc, tableId);
  const tx = new Tx(doc);
  const n = t.grid.length;
  if (boundary < 1 || boundary > n || !dTw) return tx.done();
  const MIN = 300;
  const grid = t.grid.slice();
  let d = Math.round(dTw);
  d = Math.max(MIN - grid[boundary - 1], d);
  if (boundary < n) d = Math.min(grid[boundary] - MIN, d);
  if (!d) return tx.done();
  grid[boundary - 1] += d;
  if (boundary < n) grid[boundary] -= d;
  const rows = t.rows.map((r) => {
    let g = r.props.gridBefore ?? 0;
    return {
      ...r,
      cells: r.cells.map((c) => {
        const span = c.props.gridSpan ?? 1;
        let w = 0;
        for (let k = g; k < g + span && k < n; k++) w += grid[k];
        g += span;
        return { ...c, props: { ...c.props, w: { w, type: 'dxa' } } };
      }),
    };
  });
  tx.apply({ op: 'setTableRows', table: t.id, grid, rows });
  if (t.props.w?.type === 'dxa') tx.apply({ op: 'setTableProps', table: t.id, patch: { w: { w: grid.reduce((a, b) => a + b, 0), type: 'dxa' } } });
  return tx.done();
}

interface Border {
  page: number;
  table: Table;
  boundary: number;
  x: number;
  /** px per twip in the laid-out table. */
  scale: number;
}

interface MenuItem {
  id: string;
  label: string;
  run: () => void;
  disabled?: boolean;
}

export class TableUi {
  private menu: HTMLElement | null = null;
  private picker: HTMLElement | null = null;
  private resizing: { b: Border; guide: HTMLElement; x: number } | null = null;

  constructor(private ed: DocxEditor) {}

  // ------------------------------------------------------------------ context menu

  closeMenu(): void {
    this.menu?.remove();
    this.menu = null;
    this.picker?.remove();
    this.picker = null;
  }

  private items(): (MenuItem | 'sep')[] {
    const ed = this.ed;
    const t = (s: string): string => ed.tr(s);
    const doc = ed.doc!;
    const edit = ed.isEditable();
    const hasSel = !!ed.sel && !isCollapsed(ed.sel);
    const out: (MenuItem | 'sep')[] = [
      { id: 'cut', label: t('Cut'), disabled: !edit || !hasSel, run: () => this.clip('cut') },
      { id: 'copy', label: t('Copy'), disabled: !hasSel, run: () => this.clip('copy') },
      { id: 'paste', label: t('Paste'), disabled: !edit, run: () => void this.paste() },
    ];
    const loc = ed.sel ? cellOfParagraph(doc, ed.sel.focus.para) : null;
    if (loc && edit && !doc.trackAs) {
      const tid = loc.table.id;
      const ri = loc.rowIndex;
      const g = loc.gridCol;
      const run = (f: () => EditResult): (() => void) => () => ed.apply(f());
      const other = ed.sel ? cellOfParagraph(doc, ed.sel.anchor.para) : null;
      const canMerge = !!other && other.table === loc.table && other.rowIndex === ri && other.cellIndex !== loc.cellIndex;
      out.push(
        'sep',
        { id: 'row-above', label: t('Insert row above'), run: run(() => insertRow(doc, tid, ri, 'above')) },
        { id: 'row-below', label: t('Insert row below'), run: run(() => insertRow(doc, tid, ri, 'below')) },
        { id: 'col-left', label: t('Insert column left'), run: run(() => insertColumn(doc, tid, g, 'left')) },
        { id: 'col-right', label: t('Insert column right'), run: run(() => insertColumn(doc, tid, g, 'right')) },
        'sep',
        { id: 'del-row', label: t('Delete row'), run: run(() => deleteRow(doc, tid, ri)) },
        { id: 'del-col', label: t('Delete column'), run: run(() => deleteColumn(doc, tid, g)) },
        { id: 'del-table', label: t('Delete table'), run: run(() => deleteTable(doc, tid)) },
        'sep',
        {
          id: 'merge',
          label: t('Merge cells'),
          disabled: !canMerge,
          run: run(() => mergeCellsInRow(doc, tid, ri, Math.min(loc.cellIndex, other!.cellIndex), Math.max(loc.cellIndex, other!.cellIndex))),
        },
        { id: 'split', label: t('Split cell'), disabled: (loc.cell.props.gridSpan ?? 1) < 2, run: run(() => splitCell(doc, tid, ri, loc.cellIndex)) }
      );
    }
    if (edit) out.push('sep', { id: 'link', label: t('Insert link…'), run: () => ed.formatBar.openLinkDialog() });
    return out;
  }

  openMenu(clientX: number, clientY: number): void {
    this.closeMenu();
    const ed = this.ed;
    const d = ed.host.ownerDocument;
    const m = d.createElement('div');
    m.className = 'snx-dialog snx-docx-menu';
    m.dataset['testid'] = 'docx-context-menu';
    m.setAttribute('role', 'menu');
    for (const it of this.items()) {
      if (it === 'sep') {
        if (m.lastElementChild && !m.lastElementChild.classList.contains('snx-docx-menu-sep')) m.append(Object.assign(d.createElement('div'), { className: 'snx-docx-menu-sep' }));
        continue;
      }
      const b = d.createElement('button');
      b.type = 'button';
      b.className = 'snx-docx-menu-item';
      b.textContent = it.label;
      b.dataset['testid'] = 'docx-menu-' + it.id;
      b.setAttribute('role', 'menuitem');
      b.disabled = !!it.disabled;
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', () => {
        this.closeMenu();
        it.run();
        ed.focus();
      });
      m.append(b);
    }
    const appRect = ed.app.getBoundingClientRect();
    m.style.left = clientX - appRect.left + 'px';
    m.style.top = clientY - appRect.top + 'px';
    ed.app.append(m);
    // Keep inside the editor.
    const r = m.getBoundingClientRect();
    if (r.bottom > appRect.bottom) m.style.top = Math.max(0, clientY - appRect.top - r.height) + 'px';
    if (r.right > appRect.right) m.style.left = Math.max(0, clientX - appRect.left - r.width) + 'px';
    this.menu = m;
    const off = (e: MouseEvent): void => {
      if (this.menu && !this.menu.contains(e.target as Node)) {
        this.closeMenu();
        d.removeEventListener('mousedown', off, true);
      }
    };
    d.addEventListener('mousedown', off, true);
  }

  private clip(kind: 'copy' | 'cut'): void {
    const ed = this.ed;
    ed.focus();
    ed.input.primeCopy();
    ed.host.ownerDocument.execCommand(kind);
  }

  private async paste(): Promise<void> {
    const ed = this.ed;
    const cb = navigator.clipboard;
    try {
      if (cb && typeof cb.read === 'function') {
        const items = await cb.read();
        let html = '';
        let text = '';
        for (const it of items) {
          if (it.types.includes('text/html')) html = await (await it.getType('text/html')).text();
          if (it.types.includes('text/plain')) text = await (await it.getType('text/plain')).text();
        }
        return ed.input.pasteData({ html, text });
      }
      if (cb && typeof cb.readText === 'function') return ed.input.pasteData({ text: await cb.readText() });
    } catch {
      /* permission denied */
    }
    ed.emitter.emit('error', { message: ed.tr('Use Ctrl+V to paste: the browser blocked clipboard access.') });
  }

  // ------------------------------------------------------------------ grid picker

  openPicker(anchor: HTMLElement): void {
    const ed = this.ed;
    if (this.picker) return this.closeMenu();
    this.closeMenu();
    const d = ed.host.ownerDocument;
    const ROWS = 8;
    const COLS = 10;
    const p = d.createElement('div');
    p.className = 'snx-dialog snx-docx-picker';
    p.dataset['testid'] = 'docx-table-picker';
    const grid = d.createElement('div');
    grid.className = 'snx-docx-picker-grid';
    const label = d.createElement('div');
    label.className = 'snx-docx-picker-label';
    label.textContent = ed.tr('Insert table');
    const cells: HTMLElement[] = [];
    const mark = (r: number, c: number): void => {
      cells.forEach((el, i) => el.classList.toggle('on', Math.floor(i / COLS) < r && i % COLS < c));
      label.textContent = `${c} × ${r}`;
    };
    for (let r = 1; r <= ROWS; r++) {
      for (let c = 1; c <= COLS; c++) {
        const cell = d.createElement('div');
        cell.className = 'snx-docx-picker-cell';
        cell.dataset['testid'] = 'docx-grid-cell';
        cell.dataset['r'] = String(r);
        cell.dataset['c'] = String(c);
        cell.addEventListener('mouseenter', () => mark(r, c));
        cell.addEventListener('mousedown', (e) => e.preventDefault());
        cell.addEventListener('click', () => {
          this.closeMenu();
          A.insertTableAt(ed, r, c);
          ed.focus();
        });
        cells.push(cell);
        grid.append(cell);
      }
    }
    p.append(grid, label);
    const ar = anchor.getBoundingClientRect();
    const appRect = ed.app.getBoundingClientRect();
    p.style.left = ar.left - appRect.left + 'px';
    p.style.top = ar.bottom - appRect.top + 2 + 'px';
    ed.app.append(p);
    this.picker = p;
    const off = (e: MouseEvent): void => {
      if (this.picker && !this.picker.contains(e.target as Node) && e.target !== anchor && !anchor.contains(e.target as Node)) {
        this.closeMenu();
        d.removeEventListener('mousedown', off, true);
      }
    };
    d.addEventListener('mousedown', off, true);
  }

  // ------------------------------------------------------------------ column resize

  private borderAt(clientX: number, clientY: number): Border | null {
    const ed = this.ed;
    const view = ed.view;
    const engine = ed.engine;
    const doc = ed.doc;
    if (!view || !engine || !doc || !ed.isEditable() || doc.trackAs) return null;
    const p = view.clientToPage(clientX, clientY);
    const page: PageLayout | undefined = p ? engine.pages[p.page] : undefined;
    if (!p || !page) return null;
    const tol = 3 / view.getZoom();
    let bx = NaN;
    let y0 = 0;
    let y1 = 0;
    for (const dcr of page.decor) {
      if (dcr.t !== 'line' || Math.abs(dcr.x1 - dcr.x2) > 0.5 || Math.abs(dcr.x1 - p.x) > tol) continue;
      const a = Math.min(dcr.y1, dcr.y2);
      const b = Math.max(dcr.y1, dcr.y2);
      if (p.y >= a - 1 && p.y <= b + 1) {
        bx = dcr.x1;
        y0 = a;
        y1 = b;
        break;
      }
    }
    if (Number.isNaN(bx)) return null;
    for (const pl of page.lines) {
      if (pl.y + pl.line.height < y0 || pl.y > y1) continue;
      if (pl.boxR < bx - 40 || pl.boxL > bx + 40) continue;
      const loc = cellOfParagraph(doc, pl.pl.para.id);
      if (!loc || doc.index.parent.get(loc.table.id) !== doc.body) continue;
      const tl = engine.blocks.table(loc.table, page.right - page.left);
      const tx = page.left + tl.x;
      const sum = loc.table.grid.reduce((s, w) => s + w, 0) || 1;
      for (const rb of tl.rows) {
        for (const cb of rb.cells) {
          if (Math.abs(tx + cb.x + cb.w - bx) <= 2) return { page: p.page, table: loc.table, boundary: cb.col + cb.span, x: bx, scale: tl.w / sum };
        }
      }
    }
    return null;
  }

  hover(e: MouseEvent): void {
    const s = this.ed.view?.scroll;
    if (!s) return;
    const b = this.borderAt(e.clientX, e.clientY);
    s.classList.toggle('snx-docx-colresize', !!b);
  }

  /** Begin a column-border drag if the press is on a table border. */
  startResize(e: MouseEvent): boolean {
    const b = this.borderAt(e.clientX, e.clientY);
    const ed = this.ed;
    const view = ed.view;
    if (!b || !view) return false;
    e.preventDefault();
    const d = ed.host.ownerDocument;
    const pel = view.pageElement(b.page)!;
    const guide = d.createElement('div');
    guide.className = 'snx-docx-colguide';
    guide.style.cssText = `left:${(parseFloat(pel.style.left) || 0) + b.x}px;top:${parseFloat(pel.style.top) || 0}px;height:${pel.style.height};`;
    view.layer.append(guide);
    this.resizing = { b, guide, x: b.x };
    const move = (ev: MouseEvent): void => {
      const r = this.resizing;
      const p = view.clientToPage(ev.clientX, ev.clientY);
      if (!r || !p) return;
      r.x = p.page === b.page ? p.x : r.x;
      guide.style.left = (parseFloat(pel.style.left) || 0) + r.x + 'px';
    };
    const up = (): void => {
      d.removeEventListener('mousemove', move);
      d.removeEventListener('mouseup', up);
      const r = this.resizing;
      this.resizing = null;
      guide.remove();
      if (!r || !ed.doc) return;
      const dTw = (r.x - b.x) / (b.scale || 1);
      ed.apply(resizeColumn(ed.doc, b.table.id, b.boundary, dTw), { select: ed.sel ?? undefined, label: 'Resize column' });
    };
    d.addEventListener('mousemove', move);
    d.addEventListener('mouseup', up);
    return true;
  }
}
