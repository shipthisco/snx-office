/**
 * Pointer and keyboard behaviour of the grid: click / shift-click / drag / ctrl-click selection,
 * header selection, select-all, column/row resize by dragging header borders (double-click = autofit),
 * drag auto-scroll, ctrl+wheel zoom, and Excel keyboard navigation.
 */
import { MAX_COL, MAX_ROW, type Range } from '../model';
import { pxToColWidth, pxToPt } from './axis';
import { contentHeight, contentWidth } from './paint';
import type { SheetView } from './sheetView';
import {
  addRange, cycleActive, extendCorner, extendTo, jumpEdge, lastRange, moveTo, stepCell,
  type CellPos, type Selection,
} from './selection';

export interface InteractOptions {
  /** False in view mode: resizing is a mutation. */
  canEdit: () => boolean;
  /** Apply a row/column size change (wrapped in undo by the editor). */
  resize: (axis: 'row' | 'col', indices: number[], size: number | 'auto') => void;
}

type Drag =
  | { kind: 'cells'; additive: boolean }
  | { kind: 'cols'; anchor: number }
  | { kind: 'rows'; anchor: number }
  | { kind: 'resize'; axis: 'row' | 'col'; index: number; start: number; startSize: number; pointerStart: number };

export class GridInteraction {
  private drag: Drag | null = null;
  private lastPointer: { x: number; y: number } | null = null;
  private autoRaf = 0;
  private lastClick = { t: 0, x: 0, y: 0 };

  constructor(private view: SheetView, private opts: InteractOptions) {
    const layer = view.layer;
    layer.addEventListener('pointerdown', this.onDown);
    layer.addEventListener('pointermove', this.onHover);
    view.el.addEventListener('wheel', this.onWheel, { passive: false });
    view.defaultKey = (e) => this.onKey(e);
  }

  destroy(): void {
    this.view.layer.removeEventListener('pointerdown', this.onDown);
    this.view.layer.removeEventListener('pointermove', this.onHover);
    this.view.el.removeEventListener('wheel', this.onWheel);
    this.endDrag();
  }

  // ----- pointer -----------------------------------------------------------------------------

  private onHover = (e: PointerEvent): void => {
    if (this.drag) return;
    const h = this.view.hitTest(e.clientX, e.clientY);
    const editable = this.opts.canEdit();
    let cursor = 'cell';
    if (h.area === 'colHeader') cursor = h.resizeCol >= 0 && editable ? 'col-resize' : 's-resize';
    else if (h.area === 'rowHeader') cursor = h.resizeRow >= 0 && editable ? 'row-resize' : 'e-resize';
    else if (h.area === 'corner') cursor = 'default';
    if (this.view.layer.style.cursor !== cursor) this.view.layer.style.cursor = cursor;
  };

  private onDown = (e: PointerEvent): void => {
    if (e.button !== 0 && e.button !== 2) return;
    const v = this.view;
    v.focus();
    const h = v.hitTest(e.clientX, e.clientY);
    const now = performance.now();
    const dbl = now - this.lastClick.t < 400 && Math.abs(e.clientX - this.lastClick.x) < 4 && Math.abs(e.clientY - this.lastClick.y) < 4;
    this.lastClick = { t: now, x: e.clientX, y: e.clientY };
    const additive = e.ctrlKey || e.metaKey;
    const sel = v.selection;
    // Right click inside the selection keeps it (context menus act on it).
    if (e.button === 2) {
      if (h.area === 'cell' && !inSelection(sel, h.row, h.col)) v.setSelection(moveTo(v.nav, { row: h.row, col: h.col }), false);
      return;
    }
    e.preventDefault();
    if (h.area === 'corner') {
      v.setSelection({ ranges: [{ r1: 0, c1: 0, r2: MAX_ROW, c2: MAX_COL }], active: firstCell(v), anchor: { row: 0, col: 0 } }, false);
      return;
    }
    if (h.area === 'colHeader' || h.area === 'rowHeader') {
      const axis = h.area === 'colHeader' ? 'col' : 'row';
      const rIdx = axis === 'col' ? h.resizeCol : h.resizeRow;
      if (rIdx >= 0 && this.opts.canEdit()) {
        if (dbl) {
          this.autofit(axis, rIdx);
          return;
        }
        const g = v.geometry!;
        const layout = axis === 'col' ? v.cols : v.rows;
        const pane = axis === 'col' ? (rIdx < g.fc ? g.tl : g.main) : rIdx < g.fr ? g.tl : g.main;
        const start = (axis === 'col' ? pane.ox : pane.oy) + Math.round(layout.offset(rIdx) * g.scale);
        this.drag = { kind: 'resize', axis, index: rIdx, start, startSize: layout.size(rIdx), pointerStart: axis === 'col' ? e.clientX : e.clientY };
        v.guide = { axis, pos: start + Math.round(layout.size(rIdx) * g.scale) - 1 };
        v.requestRender();
      } else if (axis === 'col') {
        const r: Range = { r1: 0, c1: h.col, r2: MAX_ROW, c2: h.col };
        if (e.shiftKey) this.extendHeader('col', sel.anchor.col, h.col);
        else v.setSelection(additive ? addRange(sel, r, { row: v.visibleRange().r1, col: h.col }) : headerSel(r, { row: v.visibleRange().r1, col: h.col }), false);
        this.drag = { kind: 'cols', anchor: e.shiftKey ? sel.anchor.col : h.col };
      } else {
        const r: Range = { r1: h.row, c1: 0, r2: h.row, c2: MAX_COL };
        if (e.shiftKey) this.extendHeader('row', sel.anchor.row, h.row);
        else v.setSelection(additive ? addRange(sel, r, { row: h.row, col: v.visibleRange().c1 }) : headerSel(r, { row: h.row, col: v.visibleRange().c1 }), false);
        this.drag = { kind: 'rows', anchor: e.shiftKey ? sel.anchor.row : h.row };
      }
    } else if (h.area === 'cell') {
      const pos = { row: h.row, col: h.col };
      if (e.shiftKey) v.setSelection(extendTo(sel, pos, v.nav), false);
      else if (additive) {
        const m = v.nav.mergeAt(h.row, h.col);
        v.setSelection(addRange(sel, m ?? { r1: h.row, c1: h.col, r2: h.row, c2: h.col }, m ? { row: m.r1, col: m.c1 } : pos), false);
      } else v.setSelection(moveTo(v.nav, pos), false);
      this.drag = { kind: 'cells', additive };
    }
    if (this.drag) {
      window.addEventListener('pointermove', this.onDragMove);
      window.addEventListener('pointerup', this.onUp);
      this.lastPointer = { x: e.clientX, y: e.clientY };
    }
  };

  private extendHeader(axis: 'row' | 'col', anchor: number, to: number): void {
    const v = this.view;
    const sel = v.selection;
    const r: Range = axis === 'col'
      ? { r1: 0, c1: Math.min(anchor, to), r2: MAX_ROW, c2: Math.max(anchor, to) }
      : { r1: Math.min(anchor, to), c1: 0, r2: Math.max(anchor, to), c2: MAX_COL };
    const ranges = sel.ranges.slice(0, -1);
    ranges.push(r);
    v.setSelection({ ranges, active: sel.active, anchor: sel.anchor }, false);
  }

  private onDragMove = (e: PointerEvent): void => {
    this.lastPointer = { x: e.clientX, y: e.clientY };
    this.applyDrag();
    this.updateAutoScroll();
  };

  private applyDrag(): void {
    const d = this.drag;
    const p = this.lastPointer;
    if (!d || !p) return;
    const v = this.view;
    const h = v.hitTest(p.x, p.y);
    if (d.kind === 'resize') {
      const g = v.geometry!;
      const delta = ((d.axis === 'col' ? p.x : p.y) - d.pointerStart) * g.dpr;
      const size = Math.max(0, d.startSize * g.scale + delta);
      v.guide = { axis: d.axis, pos: d.start + size - 1 };
      v.requestRender();
      return;
    }
    if (d.kind === 'cells') {
      const sel = v.selection;
      const next = extendTo(sel, { row: h.row, col: h.col }, v.nav);
      if (!sameRange(lastRange(next), lastRange(sel))) v.setSelection(next, false);
    } else if (d.kind === 'cols') this.extendHeader('col', d.anchor, h.col);
    else this.extendHeader('row', d.anchor, h.row);
  }

  /** While dragging past the body edges, keep scrolling (rate grows with distance). */
  private updateAutoScroll(): void {
    if (this.autoRaf || !this.drag || this.drag.kind === 'resize') return;
    const step = (): void => {
      this.autoRaf = 0;
      const p = this.lastPointer;
      const v = this.view;
      const g = v.geometry;
      if (!p || !g || !this.drag) return;
      const rect = v.el.getBoundingClientRect();
      const x = p.x - rect.left;
      const y = p.y - rect.top;
      const bx = g.main.x / g.dpr;
      const by = g.main.y / g.dpr;
      const w = v.el.clientWidth;
      const hgt = v.el.clientHeight;
      let dx = 0;
      let dy = 0;
      if (this.drag.kind !== 'rows') {
        if (x > w) dx = x - w;
        else if (x < bx && v.el.scrollLeft > 0) dx = x - bx;
      }
      if (this.drag.kind !== 'cols') {
        if (y > hgt) dy = y - hgt;
        else if (y < by && v.el.scrollTop > 0) dy = y - by;
      }
      if (!dx && !dy) return;
      v.scrollByPx(Math.sign(dx) * Math.min(60, Math.abs(dx) / 2 + 4), Math.sign(dy) * Math.min(400, (Math.abs(dy) / 2 + 4) * (Math.abs(dy) > 100 ? 4 : 1)));
      this.applyDrag();
      this.autoRaf = requestAnimationFrame(step);
    };
    this.autoRaf = requestAnimationFrame(step);
  }

  private onUp = (e: PointerEvent): void => {
    const d = this.drag;
    if (d?.kind === 'resize') {
      const v = this.view;
      const g = v.geometry!;
      const delta = ((d.axis === 'col' ? e.clientX : e.clientY) - d.pointerStart) / g.zoom;
      const size = Math.max(0, Math.round(d.startSize + delta));
      v.guide = null;
      if (size !== d.startSize) this.opts.resize(d.axis, this.resizeTargets(d.axis, d.index), size);
      v.requestRender();
    }
    this.endDrag();
  };

  /** Resizing a column inside a whole-column selection resizes every selected column (as Excel does). */
  private resizeTargets(axis: 'row' | 'col', index: number): number[] {
    const out: number[] = [];
    for (const r of this.view.selection.ranges) {
      const whole = axis === 'col' ? r.r1 === 0 && r.r2 === MAX_ROW : r.c1 === 0 && r.c2 === MAX_COL;
      const lo = axis === 'col' ? r.c1 : r.r1;
      const hi = axis === 'col' ? r.c2 : r.r2;
      if (whole && index >= lo && index <= hi && hi - lo < 5000) for (let i = lo; i <= hi; i++) out.push(i);
    }
    return out.length ? [...new Set(out)] : [index];
  }

  private autofit(axis: 'row' | 'col', index: number): void {
    this.opts.resize(axis, this.resizeTargets(axis, index), 'auto');
  }

  private endDrag(): void {
    this.drag = null;
    if (this.autoRaf) cancelAnimationFrame(this.autoRaf);
    this.autoRaf = 0;
    window.removeEventListener('pointermove', this.onDragMove);
    window.removeEventListener('pointerup', this.onUp);
  }

  private onWheel = (e: WheelEvent): void => {
    if (!e.ctrlKey && !e.metaKey) return;
    e.preventDefault();
    const v = this.view;
    v.setZoom(v.zoom * wheelZoomFactor(e.deltaY, e.deltaMode));
  };

  // ----- keyboard ----------------------------------------------------------------------------

  onKey(e: KeyboardEvent): void {
    const v = this.view;
    const nav = v.nav;
    const sel = v.selection;
    const mod = e.ctrlKey || e.metaKey;
    const key = e.key;
    let next: Selection | null = null;
    const dir: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] };
    const d = dir[key];
    if (d) {
      if (e.altKey) return;
      if (e.shiftKey) {
        const corner = extendCorner(sel);
        const to = mod ? jumpEdge(nav, corner, d[0], d[1]) : stepCell(nav, corner, d[0], d[1]);
        next = extendTo(sel, to, nav);
      } else {
        const to = mod ? jumpEdge(nav, sel.active, d[0], d[1]) : stepCell(nav, sel.active, d[0], d[1]);
        next = moveTo(nav, to);
      }
    } else if (key === 'Tab' || key === 'Enter') {
      if (key === 'Enter' && (mod || e.altKey)) return;
      const byRow = key === 'Tab';
      next = cycleActive(sel, nav, byRow, e.shiftKey);
      if (!next) {
        const [dr, dc] = byRow ? [0, e.shiftKey ? -1 : 1] : [e.shiftKey ? -1 : 1, 0];
        next = moveTo(nav, stepCell(nav, sel.active, dr, dc));
      }
    } else if (key === 'PageDown' || key === 'PageUp') {
      const sign = key === 'PageDown' ? 1 : -1;
      const body = v.bodySize();
      const from = e.shiftKey ? extendCorner(sel) : sel.active;
      let to: CellPos;
      if (e.altKey) to = { row: from.row, col: v.cols.moveBy(from.col, sign * body.w) };
      else to = { row: v.rows.moveBy(from.row, sign * body.h), col: from.col };
      // Scroll by a page too, so the active cell keeps its screen position.
      if (e.altKey) v.scrollByPx(sign * body.w * v.zoom, 0);
      else v.scrollByPx(0, sign * body.h * v.zoom);
      next = e.shiftKey ? extendTo(sel, to, nav) : moveTo(nav, to);
    } else if (key === 'Home') {
      const fc = v.sheet.view.frozenCols;
      const to = mod ? { row: v.sheet.view.frozenRows, col: fc } : { row: (e.shiftKey ? extendCorner(sel) : sel.active).row, col: 0 };
      if (mod && v.el.scrollTop === 0) to.row = 0;
      if (mod && v.el.scrollLeft === 0) to.col = 0;
      next = e.shiftKey ? extendTo(sel, to, nav) : moveTo(nav, to);
    } else if (key === 'End' && mod) {
      const to = { row: Math.max(0, nav.maxRow), col: Math.max(0, nav.maxCol) };
      next = e.shiftKey ? extendTo(sel, to, nav) : moveTo(nav, to);
    } else if (mod && (key === 'a' || key === 'A')) {
      next = { ranges: [{ r1: 0, c1: 0, r2: MAX_ROW, c2: MAX_COL }], active: sel.active, anchor: { row: 0, col: 0 } };
      v.setSelection(next, false);
      e.preventDefault();
      return;
    } else if (key === ' ' && (e.shiftKey || e.ctrlKey)) {
      const r = lastRange(sel);
      const range: Range = e.shiftKey && !e.ctrlKey ? { r1: r.r1, c1: 0, r2: r.r2, c2: MAX_COL } : e.ctrlKey && !e.shiftKey ? { r1: 0, c1: r.c1, r2: MAX_ROW, c2: r.c2 } : { r1: 0, c1: 0, r2: MAX_ROW, c2: MAX_COL };
      const ranges = sel.ranges.slice(0, -1);
      ranges.push(range);
      v.setSelection({ ranges, active: sel.active, anchor: sel.anchor }, false);
      e.preventDefault();
      return;
    }
    if (next) {
      e.preventDefault();
      v.setSelection(next);
    }
  }
}

function inSelection(sel: Selection, row: number, col: number): boolean {
  return sel.ranges.some((r) => row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2);
}

function sameRange(a: Range, b: Range): boolean {
  return a.r1 === b.r1 && a.c1 === b.c1 && a.r2 === b.r2 && a.c2 === b.c2;
}

function headerSel(r: Range, active: CellPos): Selection {
  return { ranges: [r], active, anchor: { row: r.r1, col: r.c1 } };
}

function firstCell(v: SheetView): CellPos {
  return { row: v.selection.active.row, col: v.selection.active.col };
}

/** Autofit size (zoom-1 px) of columns / rows; scans used cells only, capped for huge sheets. */
export function autofitSize(view: SheetView, axis: 'row' | 'col', index: number): number {
  const env = view.paintEnv;
  const s = view.sheet;
  if (axis === 'col') {
    let best = 0;
    const maxRow = s.cells.maxRow;
    // Excel measures every row; we cap at 100k cells around the viewport to stay interactive.
    const vis = view.visibleRange();
    const lo = maxRow > 100000 ? Math.max(0, vis.r1 - 50000) : 0;
    const hi = maxRow > 100000 ? Math.min(maxRow, vis.r1 + 50000) : maxRow;
    s.cells.forEachInColumn(index, lo, hi, (r) => {
      if (s.merges.size && s.merges.find(r, index)) return;
      const st = env.styles.get(s.getStyle(r, index));
      if (st.wrap) return;
      best = Math.max(best, contentWidth(env, r, index));
    });
    return best > 0 ? Math.ceil(best + 3) : view.cols.def;
  }
  let best = 0;
  const cw = (c: number): number => view.cols.size(c);
  for (let c = 0; c <= s.cells.maxCol; c++) {
    if (s.cells.type(index, c) === 0) continue;
    best = Math.max(best, contentHeight(env, index, c, cw(c)));
  }
  return best > 0 ? Math.max(best, view.rows.def) : view.rows.def;
}

export { pxToColWidth, pxToPt };

/**
 * Zoom multiplier for one Ctrl+wheel event. Trackpad pinches send many small pixel deltas and zoom
 * smoothly; a mouse-wheel notch (deltaY 100-120 px, or 3 lines) is capped to about a 10% step like Excel.
 */
export function wheelZoomFactor(deltaY: number, deltaMode = 0): number {
  const px = deltaMode === 1 ? deltaY * 40 : deltaMode === 2 ? deltaY * 800 : deltaY;
  const step = Math.max(-0.1, Math.min(0.1, -px * 0.01));
  return Math.exp(step);
}
