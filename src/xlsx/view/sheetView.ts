/**
 * SheetView: the canvas grid for one sheet at a time.
 *
 *   div.snx-xlsx-grid (scroll container, native scrollbars)  data-testid=xlsx-grid
 *     div.snx-xlsx-content (sized to the sheet extent)
 *       div.snx-xlsx-layer (position: sticky, viewport-sized)  <- other modules may add overlays here
 *         canvas.snx-xlsx-canvas   cells (repainted incrementally: scroll = blit + strip)
 *         canvas.snx-xlsx-overlay  headers + selection (cheap full redraw)
 *
 * Rendering happens on requestAnimationFrame only when something is dirty. Row/column positions come
 * from AxisLayout (prefix sums + binary search), so a 1M-row sheet costs the same as a 100-row one.
 */
import { fitRowsOnLoad } from './autofit';
import { Emitter } from '../../core/emitter';
import type { Range, Sheet, Workbook } from '../model';
import { MAX_COL, MAX_ROW, T_BLANK } from '../model';
import { AxisLayout, buildColLayout, buildRowLayout, defaultColPx } from './axis';
import { DisplayCache, StyleCache, TextMeasurer } from './cellCache';
import { paintPane, type CellDecorator, type Pane, type PaintEnv, type Rect } from './paint';
import { DEFAULT_OVERLAY_THEME, drawHeaders, drawSelection, type Geometry, type OverlayTheme } from './overlay';
import { cellSelection, lastRange, type CellPos, type NavSheet, type Selection } from './selection';

/** Browsers cap element sizes (~33M px in Chromium, less elsewhere); beyond this we scale scrolling. */
const MAX_DOM_PX = 8_000_000;
const HEADER_H = 20;

export interface SheetViewEvents {
  selection: { selection: Selection };
  scroll: { row: number; col: number };
  /** Row heights / column widths changed by the user. */
  layout: { axis: 'row' | 'col' };
  zoom: { zoom: number };
  /** After each rendered frame (for perf probes). */
  frame: { ms: number; full: boolean };
}

export type HitArea = 'cell' | 'colHeader' | 'rowHeader' | 'corner' | 'none';

export interface Hit {
  area: HitArea;
  row: number;
  col: number;
  /** Index whose trailing border is under the pointer (resize handle), else -1. */
  resizeRow: number;
  resizeCol: number;
  /** Pointer in CSS px relative to the grid viewport. */
  x: number;
  y: number;
}

export interface ExtraHighlight {
  range: Range;
  color: string;
  dashed?: boolean;
}

export class SheetView {
  readonly el: HTMLDivElement;
  readonly content: HTMLDivElement;
  /** Sticky viewport-sized layer: put in-cell editors, popups and drawings here. */
  readonly layer: HTMLDivElement;
  readonly canvas: HTMLCanvasElement;
  readonly overlay: HTMLCanvasElement;
  readonly events = new Emitter<SheetViewEvents>();

  sheet!: Sheet;
  zoom = 1;
  selection: Selection = cellSelection(0, 0);
  /** Extra outlined ranges (formula references, copy marquee). */
  extra: ExtraHighlight[] = [];
  /** Optional per-cell look override (conditional formatting). */
  decorate: CellDecorator | null = null;
  /** Show the fill handle (edit mode). */
  fillHandle = true;
  theme: OverlayTheme = DEFAULT_OVERLAY_THEME;
  /** Guide line drawn while resizing (device px on the overlay), or null. */
  guide: { axis: 'row' | 'col'; pos: number } | null = null;

  private ctx: CanvasRenderingContext2D;
  private octx: CanvasRenderingContext2D;
  private styles!: StyleCache;
  private display!: DisplayCache;
  private measure: TextMeasurer;
  rows: AxisLayout = new AxisLayout(20, MAX_ROW + 1);
  cols: AxisLayout = new AxisLayout(64, MAX_COL + 1);
  private rowsVersion = -1;
  private colsVersion = -1;
  private seenVersion = -1;
  private seenMerges = -1;
  private commentKeys: Set<number> | null = null;

  /** Scroll extent (rows / cols the scrollbars cover); grows as the user scrolls, like Excel. */
  private extentRows = 0;
  private extentCols = 0;
  private cssW = 0;
  private cssH = 0;
  private geo: Geometry | null = null;
  /** State of the cell canvas: geometry key and scroll it was painted at. */
  private painted: { key: string; sx: number; sy: number } | null = null;
  private dirtyCells = true;
  private raf = 0;
  private ro: ResizeObserver | null = null;
  private destroyed = false;
  private keyHandlers: ((e: KeyboardEvent) => boolean)[] = [];
  /** Vertical scroll scale when the sheet is taller than MAX_DOM_PX. */
  private yFactor = 1;

  constructor(public wb: Workbook) {
    this.el = document.createElement('div');
    this.el.className = 'snx-xlsx-grid';
    this.el.tabIndex = 0;
    this.el.dataset['testid'] = 'xlsx-grid';
    this.el.setAttribute('role', 'grid');
    this.content = document.createElement('div');
    this.content.className = 'snx-xlsx-content';
    this.layer = document.createElement('div');
    this.layer.className = 'snx-xlsx-layer';
    this.canvas = document.createElement('canvas');
    this.canvas.className = 'snx-xlsx-canvas';
    this.canvas.dataset['testid'] = 'xlsx-canvas';
    this.overlay = document.createElement('canvas');
    this.overlay.className = 'snx-xlsx-overlay';
    this.layer.append(this.canvas, this.overlay);
    this.content.append(this.layer);
    this.el.append(this.content);
    this.ctx = this.canvas.getContext('2d', { alpha: false }) ?? this.canvas.getContext('2d')!;
    this.octx = this.overlay.getContext('2d')!;
    this.measure = new TextMeasurer(document.createElement('canvas').getContext('2d')!);
    this.el.addEventListener('scroll', this.onScroll, { passive: true });
    this.el.addEventListener('keydown', this.onKeyDown);
    if (typeof ResizeObserver !== 'undefined') {
      this.ro = new ResizeObserver(() => this.requestRender(true));
      this.ro.observe(this.el);
    }
  }

  // ----- public API --------------------------------------------------------------------------

  get workbook(): Workbook {
    return this.wb;
  }

  /** Show a sheet (parsed on first access). Restores its frozen panes; selection resets to A1. */
  setSheet(sheet: Sheet, selection?: Selection): void {
    sheet.ensureLoaded();
    this.sheet = sheet;
    this.styles = new StyleCache(this.wb.styles, this.wb.theme.minorFont, this.wb.theme.majorFont);
    this.display = new DisplayCache(sheet, this.styles, this.wb.date1904);
    this.rowsVersion = this.colsVersion = this.seenVersion = this.seenMerges = -1;
    this.commentKeys = null;
    this.selection = selection ?? this.initialSelection(sheet);
    this.extentRows = this.extentCols = 0;
    this.syncModel();
    fitRowsOnLoad(this);
    this.syncModel();
    this.painted = null;
    this.el.scrollTop = 0;
    this.el.scrollLeft = 0;
    this.requestRender(true);
    this.scrollToCell(this.selection.active.row, this.selection.active.col);
    this.events.emit('selection', { selection: this.selection });
  }

  private initialSelection(sheet: Sheet): Selection {
    const a = sheet.view.activeCell;
    const m = a ? /^([A-Z]+)(\d+)$/i.exec(a) : null;
    if (m) {
      let col = 0;
      for (const ch of m[1]!.toUpperCase()) col = col * 26 + ch.charCodeAt(0) - 64;
      return cellSelection(Math.min(MAX_ROW, +m[2]! - 1), Math.min(MAX_COL, col - 1));
    }
    return cellSelection(0, 0);
  }

  setZoom(z: number): void {
    const zoom = Math.max(0.1, Math.min(4, Math.round(z * 100) / 100));
    if (zoom === this.zoom) return;
    // Keep the top-left cell in place.
    const top = this.firstVisibleCell();
    this.zoom = zoom;
    this.display?.clear();
    this.measure.clear();
    this.styles?.clear();
    this.painted = null;
    this.layoutContent();
    this.scrollToOffset(top.row, top.col);
    this.requestRender(true);
    this.events.emit('zoom', { zoom });
  }

  /** Cell data changed. Pass the range to keep the rest of the display cache. */
  invalidate(range?: Range): void {
    if (!this.display) return;
    if (range) this.display.invalidate(range.r1, range.c1, Math.min(range.r2, MAX_ROW), Math.min(range.c2, MAX_COL));
    else this.display.clear();
    this.seenVersion = this.sheet.version;
    this.commentKeys = null;
    this.requestRender(true);
  }

  /** Styles / row heights / column widths / frozen panes changed. */
  invalidateLayout(): void {
    this.rowsVersion = this.colsVersion = -1;
    this.styles?.clear();
    this.display?.clear();
    this.painted = null;
    if (this.sheet) {
      this.syncModel();
      if (this.geo) this.geo = this.computeGeometry();
    }
    this.requestRender(true);
  }

  setSelection(sel: Selection, scroll = true): void {
    this.selection = sel;
    if (scroll) {
      const r = lastRange(sel);
      const corner = { row: sel.anchor.row === r.r1 ? r.r2 : r.r1, col: sel.anchor.col === r.c1 ? r.c2 : r.c1 };
      const target = sel.ranges.length === 1 && (corner.row !== sel.active.row || corner.col !== sel.active.col) ? corner : sel.active;
      this.scrollToCell(target.row, target.col);
    }
    this.requestRender();
    this.events.emit('selection', { selection: sel });
  }

  /** Run before default keyboard navigation; return true to consume the event. */
  addKeyHandler(fn: (e: KeyboardEvent) => boolean): () => void {
    this.keyHandlers.push(fn);
    return () => {
      this.keyHandlers = this.keyHandlers.filter((h) => h !== fn);
    };
  }

  focus(): void {
    this.el.focus({ preventScroll: true });
  }

  requestRender(cells = false): void {
    if (cells) this.dirtyCells = true;
    if (this.raf || this.destroyed) return;
    this.raf = requestAnimationFrame(() => {
      this.raf = 0;
      this.render();
    });
  }

  /** Render synchronously (first paint, tests). */
  renderNow(): void {
    if (this.raf) cancelAnimationFrame(this.raf);
    this.raf = 0;
    this.render();
  }

  destroy(): void {
    this.destroyed = true;
    if (this.raf) cancelAnimationFrame(this.raf);
    this.ro?.disconnect();
    this.el.removeEventListener('scroll', this.onScroll);
    this.el.removeEventListener('keydown', this.onKeyDown);
    this.events.clear();
    this.el.remove();
  }

  /** Navigation adapter over the current sheet. */
  readonly nav: NavSheet = makeNav(this);

  /** Formatted display text of a cell (as drawn). */
  displayText(row: number, col: number): string {
    return this.display.get(row, col).text;
  }

  get paintEnv(): PaintEnv {
    return this.env();
  }

  // ----- geometry ----------------------------------------------------------------------------

  /** Make sure layouts/caches match the model (cheap integer compares when nothing changed). */
  private syncModel(): void {
    const s = this.sheet;
    if (s.rows.version !== this.rowsVersion) {
      this.rows = buildRowLayout(s.rows, s.defaultRowHeight, MAX_ROW + 1);
      this.rowsVersion = s.rows.version;
      this.painted = null;
    }
    if (s.cols.version !== this.colsVersion) {
      this.cols = buildColLayout(s.cols, defaultColPx(s.defaultColWidth, s.formatPrAttrs['defaultColWidth'] !== undefined), MAX_COL + 1);
      this.colsVersion = s.cols.version;
      this.painted = null;
    }
    if (s.version !== this.seenVersion) {
      this.display.clear();
      this.seenVersion = s.version;
      this.commentKeys = null;
      this.dirtyCells = true;
    }
    if (s.merges.version !== this.seenMerges) {
      this.seenMerges = s.merges.version;
      this.dirtyCells = true;
    }
    if (!this.commentKeys) this.commentKeys = new Set(s.comments.map((c) => c.row * 16384 + c.col));
  }

  private env(): PaintEnv {
    const g = this.geo;
    const dpr = g?.dpr ?? (window.devicePixelRatio || 1);
    return {
      sheet: this.sheet,
      rows: this.rows,
      cols: this.cols,
      scale: g?.scale ?? this.zoom * dpr,
      dpr,
      styles: this.styles,
      display: this.display,
      measure: this.measure,
      showGrid: this.sheet.view.showGridLines,
      gridColor: '#e2e3e3',
      commentKeys: this.commentKeys,
      decorate: this.decorate,
    };
  }

  private headerWidthCss(lastRow: number): number {
    const digits = Math.max(3, String(lastRow + 1).length);
    return Math.round((digits * 7 + 12) * this.zoom);
  }

  /** Size the scroll content to the extent and sync the canvas size to the viewport. */
  private layoutContent(): void {
    const zoom = this.zoom;
    const hdrW = this.headerWidthCss(this.extentRows);
    const fullW = hdrW + this.cols.offset(this.extentCols) * zoom;
    const fullH = HEADER_H * zoom + this.rows.offset(this.extentRows) * zoom;
    const domH = Math.min(fullH, MAX_DOM_PX);
    this.yFactor = fullH > MAX_DOM_PX ? (fullH - this.cssH) / Math.max(1, domH - this.cssH) : 1;
    const w = Math.ceil(fullW) + 'px';
    const h = Math.ceil(domH) + 'px';
    if (this.content.style.width !== w) this.content.style.width = w;
    if (this.content.style.height !== h) this.content.style.height = h;
  }

  /** Grow the scroll extent so the scrollbars cover used cells, the selection and the viewport. */
  private updateExtent(lastRow: number, lastCol: number): boolean {
    const s = this.sheet;
    const a = this.selection.active;
    const pageR = 60;
    const pageC = 20;
    const wantR = Math.min(MAX_ROW + 1, Math.max(s.cells.maxRow + 1 + pageR, a.row + 1 + pageR, lastRow + 1 + pageR, 200));
    const wantC = Math.min(MAX_COL + 1, Math.max(s.cells.maxCol + 1 + pageC, a.col + 1 + pageC, lastCol + 1 + pageC, 40));
    // Only grow while scrolling (shrinking would yank the scrollbar), except on sheet change.
    const r = Math.max(this.extentRows, wantR);
    const c = Math.max(this.extentCols, wantC);
    if (r === this.extentRows && c === this.extentCols) return false;
    this.extentRows = r;
    this.extentCols = c;
    this.layoutContent();
    return true;
  }

  private computeGeometry(): Geometry {
    const dpr = window.devicePixelRatio || 1;
    const zoom = this.zoom;
    const scale = zoom * dpr;
    const devW = Math.max(1, Math.round(this.cssW * dpr));
    const devH = Math.max(1, Math.round(this.cssH * dpr));
    const v = this.sheet.view;
    const fr = Math.min(v.frozenRows, MAX_ROW);
    const fc = Math.min(v.frozenCols, MAX_COL);
    const hdrH = Math.round(HEADER_H * zoom * dpr);
    // Header width depends on the digits of the last visible row; estimate from the scroll position.
    const sy = Math.round(this.el.scrollTop * this.yFactor * dpr);
    const sx = Math.round(this.el.scrollLeft * dpr);
    const approxLast = this.rows.indexAt((this.rows.offset(fr) * scale + sy + devH) / scale);
    const hdrW = Math.round(this.headerWidthCss(approxLast) * dpr);
    const frzW = Math.round(this.cols.offset(fc) * scale);
    const frzH = Math.round(this.rows.offset(fr) * scale);
    const bodyX = hdrW + frzW;
    const bodyY = hdrH + frzH;
    const mainOx = bodyX - frzW - sx;
    const mainOy = bodyY - frzH - sy;
    const mk = (x: number, y: number, w: number, h: number, ox: number, oy: number, rMin: number, rMax: number, cMin: number, cMax: number): Pane =>
      ({ x, y, w: Math.max(0, w), h: Math.max(0, h), ox, oy, rMin, rMax, cMin, cMax });
    return {
      dpr, zoom, scale, devW, devH, hdrW, hdrH, fr, fc, frzW, frzH, sx, sy,
      tl: mk(hdrW, hdrH, Math.min(frzW, devW - hdrW), Math.min(frzH, devH - hdrH), hdrW, hdrH, 0, fr - 1, 0, fc - 1),
      top: mk(bodyX, hdrH, devW - bodyX, Math.min(frzH, devH - hdrH), mainOx, hdrH, 0, fr - 1, fc, MAX_COL),
      left: mk(hdrW, bodyY, Math.min(frzW, devW - hdrW), devH - bodyY, hdrW, mainOy, fr, MAX_ROW, 0, fc - 1),
      main: mk(bodyX, bodyY, devW - bodyX, devH - bodyY, mainOx, mainOy, fr, MAX_ROW, fc, MAX_COL),
    };
  }

  // ----- rendering ---------------------------------------------------------------------------

  private render(): void {
    if (!this.sheet || this.destroyed) return;
    const t0 = performance.now();
    this.syncModel();
    const cssW = this.el.clientWidth;
    const cssH = this.el.clientHeight;
    if (cssW !== this.cssW || cssH !== this.cssH) {
      this.cssW = cssW;
      this.cssH = cssH;
      this.layer.style.width = cssW + 'px';
      this.layer.style.height = cssH + 'px';
      this.painted = null;
      this.layoutContent();
    }
    if (cssW <= 0 || cssH <= 0) return;
    let g = this.computeGeometry();
    const lastRow = this.rows.indexAt((g.main.y + g.main.h - g.main.oy) / g.scale);
    const lastCol = this.cols.indexAt((g.main.x + g.main.w - g.main.ox) / g.scale);
    if (this.updateExtent(lastRow, lastCol)) g = this.computeGeometry();
    this.geo = g;
    const env = this.env();
    for (const c of [this.canvas, this.overlay]) {
      if (c.width !== g.devW || c.height !== g.devH) {
        c.width = g.devW;
        c.height = g.devH;
        c.style.width = cssW + 'px';
        c.style.height = cssH + 'px';
        this.painted = null;
      }
    }
    const key = `${g.devW}x${g.devH}|${g.scale}|${g.hdrW}|${g.hdrH}|${g.frzW}|${g.frzH}`;
    let full = false;
    if (this.dirtyCells || !this.painted || this.painted.key !== key) {
      full = true;
      this.paintAll(env, g);
    } else if (this.painted.sx !== g.sx || this.painted.sy !== g.sy) {
      full = this.scrollBlit(env, g, g.sx - this.painted.sx, g.sy - this.painted.sy);
    }
    this.painted = { key, sx: g.sx, sy: g.sy };
    this.dirtyCells = false;
    this.paintOverlay(env, g);
    this.events.emit('frame', { ms: performance.now() - t0, full });
  }

  private paintAll(env: PaintEnv, g: Geometry): void {
    const ctx = this.ctx;
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, g.devW, g.devH);
    const all: Rect = { x: 0, y: 0, w: g.devW, h: g.devH };
    for (const p of [g.tl, g.top, g.left, g.main]) if (p.w > 0 && p.h > 0) paintPane(ctx, env, p, all);
  }

  /**
   * Shift the still-valid pixels by the scroll delta and repaint only the exposed strip. Returns true
   * when it had to fall back to a full repaint.
   */
  private scrollBlit(env: PaintEnv, g: Geometry, dx: number, dy: number): boolean {
    const ctx = this.ctx;
    const bodyX = g.main.x;
    const bodyY = g.main.y;
    const tooFar = Math.abs(dx) >= g.main.w || Math.abs(dy) >= g.main.h;
    if ((dx && dy) || tooFar) {
      this.paintAll(env, g);
      return true;
    }
    if (dy) {
      // Rows scroll in the left (frozen-cols) and main panes: region x in [hdrW, devW), y in [bodyY, devH).
      const x = g.hdrW;
      const w = g.devW - x;
      const h = g.devH - bodyY - Math.abs(dy);
      if (dy > 0) ctx.drawImage(this.canvas, x, bodyY + dy, w, h, x, bodyY, w, h);
      else ctx.drawImage(this.canvas, x, bodyY, w, h, x, bodyY - dy, w, h);
      const strip: Rect = dy > 0 ? { x, y: g.devH - dy, w, h: dy } : { x, y: bodyY, w, h: -dy };
      paintPane(ctx, env, g.left, strip);
      paintPane(ctx, env, g.main, strip);
    } else if (dx) {
      const y = g.hdrH;
      const h = g.devH - y;
      const w = g.devW - bodyX - Math.abs(dx);
      if (dx > 0) ctx.drawImage(this.canvas, bodyX + dx, y, w, h, bodyX, y, w, h);
      else ctx.drawImage(this.canvas, bodyX, y, w, h, bodyX - dx, y, w, h);
      const strip: Rect = dx > 0 ? { x: g.devW - dx, y, w: dx, h } : { x: bodyX, y, w: -dx, h };
      paintPane(ctx, env, g.top, strip);
      paintPane(ctx, env, g.main, strip);
    }
    return false;
  }

  private paintOverlay(env: PaintEnv, g: Geometry): void {
    const ctx = this.octx;
    ctx.setTransform(1, 0, 0, 1, 0, 0);
    ctx.clearRect(0, 0, g.devW, g.devH);
    const sel = this.selection;
    const a = sel.active;
    const m = this.nav.mergeAt(a.row, a.col);
    drawSelection(ctx, env, g, sel, this.theme, {
      activeRange: m ?? { r1: a.row, c1: a.col, r2: a.row, c2: a.col },
      fillHandle: this.fillHandle,
      extra: this.extra,
    });
    drawHeaders(ctx, env, g, sel, this.theme);
    if (this.guide) {
      ctx.fillStyle = this.theme.accent;
      const one = Math.max(1, Math.round(g.dpr));
      if (this.guide.axis === 'col') ctx.fillRect(Math.round(this.guide.pos), 0, one, g.devH);
      else ctx.fillRect(0, Math.round(this.guide.pos), g.devW, one);
    }
  }

  // ----- scrolling ---------------------------------------------------------------------------

  private onScroll = (): void => {
    this.requestRender();
    const c = this.firstVisibleCell();
    this.events.emit('scroll', c);
  };

  /** Top-left cell of the main pane. */
  firstVisibleCell(): CellPos {
    const v = this.sheet?.view;
    const fr = v?.frozenRows ?? 0;
    const fc = v?.frozenCols ?? 0;
    const y = this.rows.offset(fr) + (this.el.scrollTop * this.yFactor) / this.zoom;
    const x = this.cols.offset(fc) + this.el.scrollLeft / this.zoom;
    return { row: this.rows.indexAt(y), col: this.cols.indexAt(x) };
  }

  private scrollToOffset(row: number, col: number): void {
    const v = this.sheet.view;
    const top = Math.max(0, (this.rows.offset(row) - this.rows.offset(v.frozenRows)) * this.zoom);
    const left = Math.max(0, (this.cols.offset(col) - this.cols.offset(v.frozenCols)) * this.zoom);
    this.el.scrollTop = top / this.yFactor;
    this.el.scrollLeft = left;
  }

  /** Scroll by CSS px of sheet content (handles the tall-sheet scroll scaling). */
  scrollByPx(dx: number, dy: number): void {
    if (dx) this.el.scrollLeft += dx;
    if (dy) this.el.scrollTop += dy / this.yFactor;
  }

  /** Scroll the minimum amount so (row, col) is fully visible in the scrolling pane. */
  scrollToCell(row: number, col: number): void {
    if (!this.sheet) return;
    const v = this.sheet.view;
    const cssW = this.el.clientWidth || this.cssW;
    const cssH = this.el.clientHeight || this.cssH;
    if (this.updateExtent(row + 1, col + 1)) this.painted = null;
    const zoom = this.zoom;
    const hdrW = this.geo ? this.geo.hdrW / this.geo.dpr : this.headerWidthCss(row);
    const bodyW = cssW - hdrW - this.cols.offset(v.frozenCols) * zoom;
    const bodyH = cssH - HEADER_H * zoom - this.rows.offset(v.frozenRows) * zoom;
    if (row >= v.frozenRows) {
      const top = (this.rows.offset(row) - this.rows.offset(v.frozenRows)) * zoom;
      const bottom = top + this.rows.size(row) * zoom;
      const cur = this.el.scrollTop * this.yFactor;
      let next = cur;
      if (top < cur) next = top;
      else if (bottom > cur + bodyH) next = Math.min(top, bottom - bodyH);
      if (next !== cur) this.el.scrollTop = next / this.yFactor;
    }
    if (col >= v.frozenCols) {
      const left = (this.cols.offset(col) - this.cols.offset(v.frozenCols)) * zoom;
      const right = left + this.cols.size(col) * zoom;
      const cur = this.el.scrollLeft;
      let next = cur;
      if (left < cur) next = left;
      else if (right > cur + bodyW) next = Math.min(left, right - bodyW);
      if (next !== cur) this.el.scrollLeft = next;
    }
    this.requestRender();
  }

  /** Visible rows/cols of the scrolling pane (for PageUp/PageDown). */
  visibleRange(): Range {
    const g = this.geo;
    if (!g) return { r1: 0, c1: 0, r2: 30, c2: 10 };
    const p = g.main;
    return {
      r1: this.rows.indexAt((p.y - p.oy) / g.scale),
      r2: this.rows.indexAt((p.y + p.h - 1 - p.oy) / g.scale),
      c1: this.cols.indexAt((p.x - p.ox) / g.scale),
      c2: this.cols.indexAt((p.x + p.w - 1 - p.ox) / g.scale),
    };
  }

  /** Height / width of the scrolling body in zoom-1 px. */
  bodySize(): { w: number; h: number } {
    const g = this.geo;
    if (!g) return { w: 600, h: 400 };
    return { w: g.main.w / g.scale, h: g.main.h / g.scale };
  }

  get geometry(): Geometry | null {
    return this.geo;
  }

  // ----- hit testing -------------------------------------------------------------------------

  /** Map a pointer position (client coordinates) to a cell / header / resize handle. */
  hitTest(clientX: number, clientY: number): Hit {
    if (this.sheet) this.syncModel();
    const rect = this.el.getBoundingClientRect();
    const x = clientX - rect.left;
    const y = clientY - rect.top;
    const g = this.geo && this.sheet ? this.computeGeometry() : null;
    const out: Hit = { area: 'none', row: -1, col: -1, resizeRow: -1, resizeCol: -1, x, y };
    if (!g) return out;
    const dx = x * g.dpr;
    const dy = y * g.dpr;
    const inHdrX = dx < g.hdrW;
    const inHdrY = dy < g.hdrH;
    const px = dx < g.main.x ? g.left : g.main;
    const py = dy < g.main.y ? g.top : g.main;
    const pane = px === g.left ? (py === g.top ? g.tl : g.left) : py === g.top ? g.top : g.main;
    out.col = Math.max(pane.cMin, Math.min(pane.cMax, this.cols.indexAt(Math.max(0, (dx - pane.ox) / g.scale))));
    out.row = Math.max(pane.rMin, Math.min(pane.rMax, this.rows.indexAt(Math.max(0, (dy - pane.oy) / g.scale))));
    const tol = 4 * g.dpr;
    if (inHdrX && inHdrY) out.area = 'corner';
    else if (inHdrY) {
      out.area = 'colHeader';
      // Resize handle: near the right edge of a column (or the left edge of the next one).
      const xr = pane.ox + Math.round(this.cols.offset(out.col + 1) * g.scale);
      const xl = pane.ox + Math.round(this.cols.offset(out.col) * g.scale);
      if (Math.abs(dx - xr) <= tol) out.resizeCol = out.col;
      else if (Math.abs(dx - xl) <= tol && out.col > 0) out.resizeCol = this.lastVisibleBefore(this.cols, out.col);
    } else if (inHdrX) {
      out.area = 'rowHeader';
      const yb = pane.oy + Math.round(this.rows.offset(out.row + 1) * g.scale);
      const yt = pane.oy + Math.round(this.rows.offset(out.row) * g.scale);
      if (Math.abs(dy - yb) <= tol) out.resizeRow = out.row;
      else if (Math.abs(dy - yt) <= tol && out.row > 0) out.resizeRow = this.lastVisibleBefore(this.rows, out.row);
    } else out.area = 'cell';
    return out;
  }

  private lastVisibleBefore(axis: AxisLayout, i: number): number {
    let j = i - 1;
    while (j > 0 && axis.size(j) <= 0) j--;
    return j;
  }

  /** CSS px rect of a cell (merge-aware) relative to the grid viewport, for in-cell editors. */
  cellRect(row: number, col: number): { x: number; y: number; w: number; h: number } {
    this.syncModel();
    // Geometry must reflect the current scroll position, which may have changed since the last frame.
    const g = this.computeGeometry();
    const m = this.nav.mergeAt(row, col);
    const r = m ?? { r1: row, c1: col, r2: row, c2: col };
    const pane = r.r1 < g.fr ? (r.c1 < g.fc ? g.tl : g.top) : r.c1 < g.fc ? g.left : g.main;
    const x = pane.ox + Math.round(this.cols.offset(r.c1) * g.scale);
    const y = pane.oy + Math.round(this.rows.offset(r.r1) * g.scale);
    const xr = pane.ox + Math.round(this.cols.offset(r.c2 + 1) * g.scale);
    const yb = pane.oy + Math.round(this.rows.offset(r.r2 + 1) * g.scale);
    return { x: x / g.dpr, y: y / g.dpr, w: (xr - x) / g.dpr, h: (yb - y) / g.dpr };
  }

  // ----- keyboard ----------------------------------------------------------------------------

  private onKeyDown = (e: KeyboardEvent): void => {
    for (const h of this.keyHandlers) if (h(e)) return;
    this.defaultKey?.(e);
  };

  /** Default navigation handler (installed by interact.ts). */
  defaultKey: ((e: KeyboardEvent) => void) | null = null;
}

function makeNav(v: SheetView): NavSheet {
  return {
    hasValue: (r, c) => v.sheet.cells.type(r, c) > T_BLANK,
    rowHidden: (r) => v.rows.size(r) <= 0,
    colHidden: (c) => v.cols.size(c) <= 0,
    mergeAt: (r, c) => (v.sheet.merges.size ? v.sheet.merges.find(r, c) : undefined),
    expandMerges: (r) => (v.sheet.merges.size ? v.sheet.merges.expand(r) : r),
    get maxRow() {
      return v.sheet.cells.maxRow;
    },
    get maxCol() {
      return v.sheet.cells.maxCol;
    },
  };
}
