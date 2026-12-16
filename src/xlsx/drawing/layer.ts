/**
 * Pictures and charts of the visible sheet as read-only overlays above the cell canvas. Elements are
 * created once per sheet and repositioned on every rendered grid frame (a few style writes per object);
 * charts are repainted only when their size or the workbook data changed, and only while visible.
 */
import type { Sheet, Workbook } from '../model';
import type { SheetView } from '../view/sheetView';
import { EMU_PER_PX, readChart, readDrawing, type Anchor, type CellAnchor, type ChartModel, type DrawingObject } from './reader';
import { chartData, paintChart } from './chartPaint';
import { drawingEpoch } from './shift';

interface Item {
  obj: DrawingObject;
  el: HTMLElement;
  chart?: ChartModel | null;
  canvas?: HTMLCanvasElement;
  paintedKey?: string;
}

const MIME: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff' };

export class DrawingLayer {
  readonly el: HTMLDivElement;
  private items: Item[] = [];
  private shownFor: Sheet | null = null;
  private perSheet = new WeakMap<Sheet, DrawingObject[]>();
  private urls = new Map<string, string>();
  private dataVersion = 0;
  private epoch = drawingEpoch();
  private off: () => void;

  constructor(private view: SheetView, private wb: () => Workbook) {
    this.el = document.createElement('div');
    this.el.className = 'snx-xlsx-drawings';
    this.el.dataset['testid'] = 'xlsx-drawings';
    view.layer.insertBefore(this.el, view.overlay);
    this.off = view.events.on('frame', () => this.position());
  }

  /** Objects of a sheet (parsed once). */
  objectsOf(sheet: Sheet): DrawingObject[] {
    let list = this.perSheet.get(sheet);
    if (!list) {
      list = [];
      const pkg = this.wb().pkg;
      if (pkg) for (const d of sheet.drawings) list.push(...readDrawing(pkg, d.path));
      this.perSheet.set(sheet, list);
    }
    return list;
  }

  /** The visible sheet changed: rebuild its overlay elements. */
  sheetShown(): void {
    const sheet = this.view.sheet;
    if (sheet === this.shownFor) return;
    this.shownFor = sheet;
    this.el.replaceChildren();
    this.items = [];
    if (!sheet) return;
    for (const obj of this.objectsOf(sheet)) {
      const el = document.createElement('div');
      el.className = 'snx-xlsx-drawing';
      el.dataset['testid'] = obj.kind === 'chart' ? 'xlsx-chart' : 'xlsx-image';
      if (obj.name) el.title = obj.name;
      const item: Item = { obj, el };
      if (obj.kind === 'image') {
        const url = this.urlFor(obj.path);
        if (!url) continue;
        const img = document.createElement('img');
        img.src = url;
        img.alt = obj.name;
        img.draggable = false;
        el.append(img);
      } else {
        item.canvas = document.createElement('canvas');
        el.append(item.canvas);
      }
      el.style.display = 'none';
      this.el.append(el);
      this.items.push(item);
    }
    this.position();
  }

  /** Workbook replaced: drop caches and blob URLs. */
  reset(): void {
    for (const u of this.urls.values()) URL.revokeObjectURL(u);
    this.urls.clear();
    this.perSheet = new WeakMap();
    this.shownFor = null;
    this.items = [];
    this.el.replaceChildren();
  }

  /** Cell values changed: charts repaint on the next frame. */
  invalidate(): void {
    this.dataVersion++;
    if (this.items.some((i) => i.canvas)) this.view.requestRender();
  }

  destroy(): void {
    this.off();
    this.reset();
    this.el.remove();
  }

  private urlFor(path: string): string | null {
    let u = this.urls.get(path);
    if (u) return u;
    const bytes = this.wb().pkg?.bytes(path);
    if (!bytes || typeof URL.createObjectURL !== 'function') return null;
    const ext = path.slice(path.lastIndexOf('.') + 1).toLowerCase();
    u = URL.createObjectURL(new Blob([bytes as BlobPart], { type: MIME[ext] ?? 'application/octet-stream' }));
    this.urls.set(path, u);
    return u;
  }

  /** Device-px box of an anchor in the current geometry, or null. */
  private box(a: Anchor): { x: number; y: number; w: number; h: number; main: boolean } | null {
    const g = this.view.geometry;
    if (!g) return null;
    const rows = this.view.rows;
    const cols = this.view.cols;
    const s = g.scale;
    const px = (c: CellAnchor): { x: number; y: number } => ({
      x: (c.col < g.fc ? g.hdrW : g.main.ox) + (cols.offset(c.col) + c.colOff / EMU_PER_PX) * s,
      y: (c.row < g.fr ? g.hdrH : g.main.oy) + (rows.offset(c.row) + c.rowOff / EMU_PER_PX) * s,
    });
    let x: number;
    let y: number;
    let main = true;
    if (a.from) {
      ({ x, y } = px(a.from));
      main = a.from.row >= g.fr && a.from.col >= g.fc;
    } else if (a.pos) {
      x = g.main.ox + (a.pos.x / EMU_PER_PX) * s;
      y = g.main.oy + (a.pos.y / EMU_PER_PX) * s;
    } else return null;
    let w: number;
    let h: number;
    if (a.to && !a.ext) {
      const e = px(a.to);
      w = e.x - x;
      h = e.y - y;
    } else if (a.ext) {
      w = (a.ext.cx / EMU_PER_PX) * s;
      h = (a.ext.cy / EMU_PER_PX) * s;
    } else return null;
    return { x, y, w, h, main };
  }

  /** Reposition every overlay for the current scroll / zoom (called after each grid frame). */
  position(): void {
    if (this.epoch !== drawingEpoch()) {
      // anchors were rewritten by an insert/delete: re-read the parts
      this.epoch = drawingEpoch();
      this.perSheet = new WeakMap();
      this.shownFor = null;
      this.sheetShown();
      return;
    }
    if (!this.items.length) return;
    const g = this.view.geometry;
    if (!g) return;
    const dpr = g.dpr;
    const wb = this.wb();
    const dataKey = this.dataVersion + ':' + wb.sheets.reduce((a, s) => a + s.version, 0);
    for (const it of this.items) {
      const b = this.box(it.obj.anchor);
      if (!b || b.w < 1 || b.h < 1 || b.x > g.devW || b.y > g.devH || b.x + b.w < g.hdrW || b.y + b.h < g.hdrH) {
        it.el.style.display = 'none';
        continue;
      }
      const st = it.el.style;
      st.display = '';
      const x = b.x / dpr;
      const y = b.y / dpr;
      const w = b.w / dpr;
      const h = b.h / dpr;
      st.transform = `translate(${x}px, ${y}px)`;
      st.width = w + 'px';
      st.height = h + 'px';
      // Objects in the scrolling pane never cover headers or frozen panes.
      const minX = (b.main ? g.main.x : g.hdrW) / dpr;
      const minY = (b.main ? g.main.y : g.hdrH) / dpr;
      const cl = Math.max(0, minX - x);
      const ct = Math.max(0, minY - y);
      st.clipPath = cl || ct ? `inset(${ct}px 0 0 ${cl}px)` : '';
      if (it.canvas) this.paintChart(it, w, h, dpr, dataKey);
    }
  }

  private paintChart(it: Item, w: number, h: number, dpr: number, dataKey: string): void {
    const key = `${Math.round(w)}x${Math.round(h)}@${dpr}|${dataKey}`;
    if (it.paintedKey === key) return;
    it.paintedKey = key;
    if (it.chart === undefined) {
      const src = this.wb().pkg?.text(it.obj.path);
      try {
        it.chart = src ? readChart(src) : null;
      } catch {
        it.chart = null;
      }
    }
    const c = it.canvas!;
    const cw = Math.max(1, Math.round(w * dpr));
    const ch = Math.max(1, Math.round(h * dpr));
    if (c.width !== cw) c.width = cw;
    if (c.height !== ch) c.height = ch;
    const ctx = c.getContext('2d');
    if (!ctx) return;
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    if (!it.chart) {
      ctx.fillStyle = '#f3f3f3';
      ctx.fillRect(0, 0, w, h);
      return;
    }
    const wb = this.wb();
    const palette = wb.theme.colors.slice(4, 10).map((c) => '#' + c);
    paintChart(ctx, it.chart, chartData(wb, it.chart, palette), w, h);
  }
}
