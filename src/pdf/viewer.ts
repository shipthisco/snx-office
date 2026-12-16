/**
 * Continuous-scroll page surface. Pages are absolutely positioned placeholders sized from a
 * prefix-sum layout; on scroll (coalesced to one rAF) the visible range is found by binary search,
 * and only those pages plus a small prefetch window get canvases. Pages that fall out of the
 * window are cancelled and released, so memory is bounded regardless of page count.
 */
import { Emitter } from '../core/emitter';
import { h, rafThrottle } from '../core/dom';
import {
  clampZoom,
  computeLayout,
  currentPage,
  fitPageZoom,
  fitWidthZoom,
  keepRange,
  normRotation,
  outputScale,
  visibleRange,
  type Layout,
  type PageSize,
  type SpreadMode,
} from './geometry';
import { PageView, type LinkTarget } from './page-view';
import type { PDFDocumentProxy, PDFPageProxy } from './pdfjs';
import { initialPages, type PageEntry } from './pages';
import { goToDest, installInput, updateDetail } from './viewer-input';

export type ZoomMode = 'custom' | 'auto' | 'page-width' | 'page-fit';

export interface ViewerEvents {
  pagechange: { page: number };
  zoomchange: { zoom: number; mode: ZoomMode };
  layoutchange: Record<string, never>;
  textlayer: { page: number; view: PageView };
  /** A page got (or re-got, e.g. after rotation) its canvas: overlay layers attach here. */
  pagelayers: { view: PageView; page: PDFPageProxy; rot: number };
  /** A page left the render window; overlay layers must detach. */
  pagerelease: { view: PageView };
  /** The page list changed (page operations). */
  pageschange: Record<string, never>;
}

const GAP = 10;
const PADDING = 12;
/** Max concurrent page rasterisations. */
const MAX_ACTIVE = 2;
/** Pixel cap per canvas (~16.7 MP is the strictest browser limit). */
const MAX_CANVAS_PIXELS = 16_777_216;
/** Total raster pixels kept for main canvases (~4 viewports at DPR 2; ~140 MB). */
const PIXEL_BUDGET = 36_000_000;
const ZOOM_SETTLE_MS = 160;
const MAX_VISIBLE = 16;
const DETAIL_DELAY_MS = 120;

export interface ViewerHooks {
  t(s: string): string;
  /** External link activation is handled by the anchor; internal ones come here. */
  onExternalLink?(url: string): void;
}

export class Viewer {
  readonly scrollEl: HTMLDivElement;
  readonly contentEl: HTMLDivElement;
  readonly events = new Emitter<ViewerEvents>();
  doc: PDFDocumentProxy | null = null;
  /** Source documents by id (0 = the opened file). */
  readonly sources = new Map<number, PDFDocumentProxy>();
  /** Displayed pages, in order. */
  entries: PageEntry[] = [];
  private pages = new Map<number, PDFPageProxy>();
  private pageLoads = new Map<number, Promise<PDFPageProxy>>();
  /** Intrinsic size per entry key (without the user rotation). */
  private baseSizes = new Map<number, PageSize>();
  sizes: PageSize[] = [];
  private views: PageView[] = [];
  private viewByKey = new Map<number, PageView>();
  layout: Layout = computeLayout([], { zoom: 1, rotation: 0, spread: 'none', gap: GAP, padding: PADDING, viewportWidth: 0 });
  zoom = 1;
  zoomMode: ZoomMode = 'auto';
  rotation = 0;
  spread: SpreadMode = 'none';
  current = 0;
  private live = new Set<number>();
  private active = 0;
  private lastTop = 0;
  private dir: 1 | -1 = 1;
  private settling = false;
  private settleTimer = 0;
  private detailTimer = 0;
  private destroyed = false;
  private ro: ResizeObserver | null = null;
  private hand = false;
  private schedule: () => void;
  private sizesComplete = false;
  /** Per-page link layers resolve destinations through this. */
  private hooks: ViewerHooks;

  constructor(parent: HTMLElement, hooks: ViewerHooks) {
    this.hooks = hooks;
    this.contentEl = h('div', { class: 'snx-pdf-content' });
    this.scrollEl = h('div', { class: 'snx-pdf-scroll', 'data-testid': 'pdf-scroll', tabindex: '0' }, this.contentEl);
    parent.append(this.scrollEl);
    this.schedule = rafThrottle(() => this.update());
    this.scrollEl.addEventListener('scroll', this.schedule, { passive: true });
    installInput(this);
    if (typeof ResizeObserver !== 'undefined') {
      this.ro = new ResizeObserver(() => this.onResize());
      this.ro.observe(this.scrollEl);
    }
  }

  pageRotation(i: number): number {
    return this.entries[i]?.rotate ?? 0;
  }

  get pageCount(): number {
    return this.sizes.length;
  }

  /** Show the document; resolves once page 1 is painted. Remaining page sizes load in the background. */
  async setDocument(doc: PDFDocumentProxy): Promise<void> {
    this.doc = doc;
    this.sources.set(0, doc);
    const n = doc.numPages;
    this.entries = initialPages(n);
    const first = await this.getPage(0);
    const s0 = sizeOf(first);
    this.baseSizes.set(0, s0);
    // Until known, every page is assumed to be the size of page 1 (as most documents are).
    this.sizes = new Array(n).fill(null).map(() => ({ ...s0 }));
    this.views = [];
    const frag = document.createDocumentFragment();
    for (let i = 0; i < n; i++) {
      const pv = this.makeView(i, this.entries[i]);
      pv.setUserUnit(first.userUnit);
      this.views.push(pv);
      frag.append(pv.el);
    }
    this.contentEl.replaceChildren(frag);
    this.applyZoomMode(false);
    this.relayout(null);
    // Paint page 1 right away, before anything else competes for the worker.
    const firstPaint = this.drawPage(0);
    this.update();
    await firstPaint.catch(() => undefined);
    void this.loadAllSizes();
  }

  private makeView(i: number, e: PageEntry): PageView {
    const pv = new PageView(i, {
      t: this.hooks.t,
      onLink: (l) => void this.followLink(l),
      onTextLayer: (v) => this.events.emit('textlayer', { page: v.index, view: v }),
      onLayers: (v, page, rot) => this.events.emit('pagelayers', { view: v, page, rot }),
      onRelease: (v) => this.events.emit('pagerelease', { view: v }),
    });
    pv.key = e.key;
    pv.extraRotation = e.rotate;
    // Widgets of every file (opened or merged) are drawn by the HTML form layer.
    pv.htmlForms = true;
    this.viewByKey.set(e.key, pv);
    return pv;
  }

  /**
   * Replace the page list (page operations). Views are reused by entry key, so pages that only
   * moved keep their canvas; only placeholders are created for new pages. O(pages) DOM moves, no
   * rasterisation beyond the visible window.
   */
  setPages(entries: PageEntry[]): void {
    const anchorKey = this.entries[this.current]?.key;
    const keep = new Set(entries.map((e) => e.key));
    for (const [key, v] of this.viewByKey) {
      if (!keep.has(key)) {
        v.destroy();
        this.viewByKey.delete(key);
      }
    }
    for (const i of [...this.live]) {
      const v = this.views[i];
      if (!v || !keep.has(v.key)) this.live.delete(i);
    }
    const oldLive = new Set([...this.live].map((i) => this.views[i]?.key));
    this.live.clear();
    this.entries = entries.slice();
    const frag = document.createDocumentFragment();
    this.views = entries.map((e, i) => {
      let v = this.viewByKey.get(e.key);
      if (!v) v = this.makeView(i, e);
      v.setIndex(i);
      if (v.extraRotation !== e.rotate) {
        v.extraRotation = e.rotate;
        v.release();
      }
      if (oldLive.has(e.key) && v.hasContent) this.live.add(i);
      frag.append(v.el);
      return v;
    });
    this.contentEl.replaceChildren(frag);
    const fallback = this.sizes[0] ?? { w: 612, h: 792, rotate: 0 };
    this.sizes = entries.map((e) => {
      const b = this.baseSizes.get(e.key) ?? (e.blank ? { w: e.blank.w, h: e.blank.h, rotate: 0 } : fallback);
      return { w: b.w, h: b.h, rotate: normRotation(b.rotate + e.rotate) };
    });
    let cur = entries.findIndex((e) => e.key === anchorKey);
    if (cur < 0) cur = Math.min(this.current, entries.length - 1);
    this.current = Math.max(0, cur);
    this.applyZoomMode(false);
    this.relayout(null);
    if (entries.length) this.goToPage(this.current);
    this.events.emit('pageschange', {});
    this.events.emit('pagechange', { page: this.current });
    if (this.sizesComplete) void this.loadAllSizes();
  }

  getPage(i: number): Promise<PDFPageProxy> {
    const e = this.entries[i];
    if (!e) return Promise.reject(new Error('No page ' + (i + 1)));
    return this.getEntryPage(e);
  }

  getEntryPage(e: PageEntry): Promise<PDFPageProxy> {
    const p = this.pages.get(e.key);
    if (p) return Promise.resolve(p);
    let pr = this.pageLoads.get(e.key);
    if (!pr) {
      const doc = this.sources.get(e.src);
      if (!doc) return Promise.reject(new Error('Missing source document'));
      pr = doc.getPage(e.index + 1).then((pg) => {
        this.pages.set(e.key, pg);
        this.pageLoads.delete(e.key);
        return pg;
      });
      this.pageLoads.set(e.key, pr);
    }
    return pr;
  }

  /** Display index of a page of the opened file, or -1 if it was deleted. */
  displayIndexOf(src: number, index: number): number {
    return this.entries.findIndex((e) => e.src === src && e.index === index);
  }

  /** Force a re-render of page i (e.g. after hiding one of its original annotations). */
  invalidate(i: number): void {
    const v = this.views[i];
    if (!v) return;
    v.bumpRevision();
    this.schedule();
  }

  private async loadAllSizes(): Promise<void> {
    this.sizesComplete = false;
    const BATCH = 32;
    const todo = () => this.entries.map((e, i) => (this.baseSizes.has(e.key) ? -1 : i)).filter((i) => i >= 0);
    let idx = todo();
    while (idx.length && !this.destroyed) {
      const batch = idx.slice(0, BATCH);
      const entries = batch.map((i) => this.entries[i]);
      const pages = await Promise.all(entries.map((e) => this.getEntryPage(e).catch(() => null)));
      if (this.destroyed) return;
      let changed = false;
      pages.forEach((pg, k) => {
        const e = entries[k];
        if (!pg) {
          this.baseSizes.set(e.key, this.sizes[0]);
          return;
        }
        const s = sizeOf(pg);
        this.baseSizes.set(e.key, s);
        const i = this.entries.indexOf(e);
        if (i < 0) return;
        const full = { w: s.w, h: s.h, rotate: normRotation(s.rotate + e.rotate) };
        const o = this.sizes[i];
        if (full.w !== o.w || full.h !== o.h || full.rotate !== o.rotate) {
          this.sizes[i] = full;
          changed = true;
        }
        this.views[i].setUserUnit(pg.userUnit);
      });
      if (changed) this.relayout(this.captureAnchor());
      // Yield so scrolling/painting keeps priority.
      await new Promise((r) => setTimeout(r, 0));
      idx = todo();
    }
    this.sizesComplete = true;
  }

  get allSizesKnown(): boolean {
    return this.sizesComplete;
  }

  // ---------- layout ----------

  private relayout(anchor: Anchor | null): void {
    const vw = this.scrollEl.clientWidth;
    this.layout = computeLayout(this.sizes, { zoom: this.zoom, rotation: this.rotation, spread: this.spread, gap: GAP, padding: PADDING, viewportWidth: vw });
    const L = this.layout;
    this.contentEl.style.width = L.width + 'px';
    this.contentEl.style.height = L.height + 'px';
    for (let i = 0; i < this.views.length; i++) this.views[i].place(L.x[i], L.y[i], L.w[i], L.h[i], this.zoom);
    if (anchor) this.restoreAnchor(anchor);
    this.events.emit('layoutchange', {});
    this.schedule();
  }

  private captureAnchor(clientX?: number, clientY?: number): Anchor {
    const L = this.layout;
    const r = this.scrollEl.getBoundingClientRect();
    const px = clientX != null ? clientX - r.left : this.scrollEl.clientWidth / 2;
    const py = clientY != null ? clientY - r.top : 0;
    const cx = this.scrollEl.scrollLeft + px;
    const cy = this.scrollEl.scrollTop + py;
    let page = this.current;
    const [a, b] = visibleRange(L, cy - 1, cy + 1);
    if (b >= a) page = a;
    const fy = L.h[page] ? (cy - L.y[page]) / L.h[page] : 0;
    const fx = L.w[page] ? (cx - L.x[page]) / L.w[page] : 0;
    return { page, fx, fy, px, py };
  }

  private restoreAnchor(a: Anchor): void {
    const L = this.layout;
    if (a.page >= L.count) return;
    this.scrollEl.scrollTop = L.y[a.page] + a.fy * L.h[a.page] - a.py;
    this.scrollEl.scrollLeft = L.x[a.page] + a.fx * L.w[a.page] - a.px;
  }

  private onResize(): void {
    if (!this.doc || this.destroyed) return;
    const anchor = this.captureAnchor();
    this.applyZoomMode(false);
    this.relayout(anchor);
  }

  private fitParams() {
    return {
      sizes: this.sizes,
      page: this.current,
      rotation: this.rotation,
      spread: this.spread,
      gap: GAP,
      padding: PADDING,
      viewportWidth: this.scrollEl.clientWidth || 800,
      viewportHeight: this.scrollEl.clientHeight || 600,
    };
  }

  /** Recompute zoom for fit modes. Returns true when it changed. */
  private applyZoomMode(emit = true): boolean {
    if (!this.sizes.length || this.zoomMode === 'custom') return false;
    const p = this.fitParams();
    let z = this.zoom;
    if (this.zoomMode === 'page-width') z = fitWidthZoom(p);
    else if (this.zoomMode === 'page-fit') z = fitPageZoom(p);
    else z = Math.min(fitWidthZoom(p), 1.25);
    // Ignore sub-pixel jitter (e.g. a scrollbar appearing).
    if (Math.abs(z - this.zoom) < 0.002) return false;
    this.zoom = z;
    this.startSettle();
    if (emit) this.events.emit('zoomchange', { zoom: z, mode: this.zoomMode });
    else queueMicrotask(() => this.events.emit('zoomchange', { zoom: this.zoom, mode: this.zoomMode }));
    return true;
  }

  setZoom(z: number, mode: ZoomMode = 'custom', clientX?: number, clientY?: number): void {
    const anchor = this.captureAnchor(clientX, clientY);
    this.zoomMode = mode;
    if (mode === 'custom') {
      const nz = clampZoom(z);
      if (nz === this.zoom) return;
      this.zoom = nz;
      this.startSettle();
      this.events.emit('zoomchange', { zoom: nz, mode });
    } else if (!this.applyZoomMode(true)) {
      this.events.emit('zoomchange', { zoom: this.zoom, mode });
      return;
    }
    this.relayout(anchor);
  }

  /** While zoom changes rapidly, canvases are only CSS-stretched; re-render once it settles. */
  private startSettle(): void {
    this.settling = true;
    clearTimeout(this.settleTimer);
    this.settleTimer = window.setTimeout(() => {
      this.settling = false;
      this.schedule();
    }, ZOOM_SETTLE_MS);
  }

  setRotation(deg: number): void {
    const anchorPage = this.current;
    this.rotation = normRotation(deg);
    this.applyZoomMode();
    this.relayout(null);
    this.goToPage(anchorPage);
  }

  setSpread(s: SpreadMode): void {
    const anchorPage = this.current;
    this.spread = s;
    this.applyZoomMode();
    this.relayout(null);
    this.goToPage(anchorPage);
  }

  // ---------- rendering ----------

  private update(): void {
    if (!this.doc || this.destroyed) return;
    const L = this.layout;
    const top = this.scrollEl.scrollTop;
    const bottom = top + (this.scrollEl.clientHeight || 800);
    if (top !== this.lastTop) this.dir = top > this.lastTop ? 1 : -1;
    this.lastTop = top;
    const [a, b0] = visibleRange(L, top, bottom);
    // Safety cap: even if the viewport is absurdly tall (host without a height), never rasterise more than this.
    const b = Math.min(b0, a + MAX_VISIBLE - 1);
    const left = this.scrollEl.scrollLeft;
    const cur = currentPage(L, top, bottom, left, left + (this.scrollEl.clientWidth || 1000));
    if (cur !== this.current) {
      this.current = cur;
      this.events.emit('pagechange', { page: cur });
    }
    const [ka, kb] = keepRange(a, b, L.count, this.dir, 2, 1);
    // Visible pages nearest the current page first, then prefetch in scroll direction, then behind.
    const order: number[] = [];
    if (b >= a) {
      for (let i = a; i <= b; i++) order.push(i);
      order.sort((x, y) => Math.abs(x - cur) - Math.abs(y - cur));
      if (this.dir > 0) for (let i = b + 1; i <= kb; i++) order.push(i);
      else for (let i = a - 1; i >= ka; i--) order.push(i);
      if (this.dir > 0) for (let i = a - 1; i >= ka; i--) order.push(i);
      else for (let i = b + 1; i <= kb; i++) order.push(i);
    }
    // Raster budget: visible pages always; prefetch only while the total pixel count stays bounded
    // (at 400 % one page alone can be 16 MP, so the window shrinks as zoom grows).
    const dpr = window.devicePixelRatio || 1;
    const keep = new Set<number>();
    let pixels = 0;
    order.forEach((i, k) => {
      const os = outputScale(L.w[i], L.h[i], dpr, MAX_CANVAS_PIXELS);
      const cost = L.w[i] * L.h[i] * os * os;
      const visible = i >= a && i <= b;
      if (visible || pixels + cost <= PIXEL_BUDGET || k === 0) {
        keep.add(i);
        pixels += cost;
      }
    });
    for (const i of [...this.live]) {
      if (!keep.has(i)) {
        this.views[i].release();
        this.live.delete(i);
        const pg = this.pages.get(this.entries[i]?.key ?? -1);
        // Frees parsed operator lists and decoded images held for this page.
        if (pg) pg.cleanup();
      }
    }
    clearTimeout(this.detailTimer);
    this.detailTimer = window.setTimeout(() => this.updateDetail(), DETAIL_DELAY_MS);
    if (b < a) return;
    const params = this.drawParams();
    for (const i of order) {
      if (this.active >= MAX_ACTIVE) break;
      if (!keep.has(i)) continue;
      const pv = this.views[i];
      if (pv.isRendering) continue;
      // While zooming, keep the stretched canvas; only fill pages that have none.
      if (this.settling && pv.hasCanvas()) continue;
      if (!pv.needsDraw(params, L.w[i], L.h[i])) continue;
      void this.drawPage(i);
    }
  }

  /**
   * At high zoom the main canvas is capped below devicePixelRatio; once scrolling pauses, render the
   * visible part of such pages at full resolution into a small overlay canvas.
   */
  private updateDetail(): void {
    if (this.destroyed || this.settling || !this.doc) return;
    updateDetail(this, this.views, this.live, this.drawParams(), MAX_VISIBLE);
  }

  private drawParams() {
    return { zoom: this.zoom, rotation: this.rotation, dpr: window.devicePixelRatio || 1, maxPixels: MAX_CANVAS_PIXELS };
  }

  private async drawPage(i: number): Promise<void> {
    this.active++;
    this.live.add(i);
    try {
      const page = await this.getPage(i);
      if (this.destroyed || !this.live.has(i)) return;
      const L = this.layout;
      await this.views[i].draw(page, this.drawParams(), L.w[i], L.h[i]);
    } catch (e) {
      console.warn('[snx-pdf] page render failed', i + 1, e);
    } finally {
      this.active--;
      if (!this.destroyed) this.schedule();
    }
  }

  /** True when nothing visible is waiting to render (thumbnails use this to stay out of the way). */
  isIdle(): boolean {
    if (this.active > 0 || this.settling) return false;
    const L = this.layout;
    const top = this.scrollEl.scrollTop;
    const [a, b] = visibleRange(L, top, top + this.scrollEl.clientHeight);
    const params = this.drawParams();
    for (let i = a; i <= b; i++) if (this.views[i].needsDraw(params, L.w[i], L.h[i])) return false;
    return true;
  }

  view(i: number): PageView | undefined {
    return this.views[i];
  }

  stats(): { liveViews: number; active: number } {
    return { liveViews: this.live.size, active: this.active };
  }

  // ---------- navigation ----------

  goToPage(i: number, offsetY = 0, offsetX: number | null = null): void {
    const L = this.layout;
    if (!L.count) return;
    const p = Math.max(0, Math.min(L.count - 1, i));
    this.scrollEl.scrollTop = Math.max(0, L.y[p] - (offsetY ? 0 : GAP / 2) + offsetY);
    if (offsetX != null) this.scrollEl.scrollLeft = Math.max(0, L.x[p] + offsetX - 20);
    if (this.current !== p) {
      this.current = p;
      this.events.emit('pagechange', { page: p });
    }
    this.schedule();
  }

  /** Scroll so that the content rectangle is visible, with a margin. */
  scrollIntoView(page: number, el: HTMLElement): void {
    const L = this.layout;
    const pr = this.views[page].el.getBoundingClientRect();
    const er = el.getBoundingClientRect();
    const y = L.y[page] + (er.top - pr.top);
    const x = L.x[page] + (er.left - pr.left);
    const st = this.scrollEl;
    if (y < st.scrollTop + 40 || y + er.height > st.scrollTop + st.clientHeight - 40) st.scrollTop = y - st.clientHeight / 3;
    if (x < st.scrollLeft || x + er.width > st.scrollLeft + st.clientWidth) st.scrollLeft = x - st.clientWidth / 3;
  }

  next(): void {
    const L = this.layout;
    const row = L.pageRow[this.current] ?? 0;
    if (row + 1 < L.rowFirst.length) this.goToPage(L.rowFirst[row + 1]);
  }

  prev(): void {
    const L = this.layout;
    const row = L.pageRow[this.current] ?? 0;
    // If the current row is scrolled into, go to its top first.
    if (this.scrollEl.scrollTop > L.rowTop[row] + 2) this.goToPage(L.rowFirst[row]);
    else if (row > 0) this.goToPage(L.rowFirst[row - 1]);
  }

  /** Resolve a named or explicit destination and scroll to it. */
  goToDest(dest: string | unknown[] | null | undefined): Promise<void> {
    return goToDest(this, dest);
  }

  private async followLink(l: LinkTarget): Promise<void> {
    if (l.dest != null) await this.goToDest(l.dest);
    else if (l.url) this.hooks.onExternalLink?.(l.url);
  }

  setHandTool(on: boolean): void {
    this.hand = on;
    this.scrollEl.classList.toggle('snx-pdf-hand', on);
  }

  get handTool(): boolean {
    return this.hand;
  }

  destroy(): void {
    this.destroyed = true;
    clearTimeout(this.settleTimer);
    clearTimeout(this.detailTimer);
    this.ro?.disconnect();
    for (const v of this.views) v.destroy();
    this.views = [];
    this.viewByKey.clear();
    this.live.clear();
    this.events.clear();
    this.scrollEl.remove();
  }
}

interface Anchor {
  page: number;
  fx: number;
  fy: number;
  px: number;
  py: number;
}

export function sizeOf(pg: PDFPageProxy): PageSize {
  const [x1, y1, x2, y2] = pg.view;
  const u = pg.userUnit || 1;
  return { w: Math.abs(x2 - x1) * u, h: Math.abs(y2 - y1) * u, rotate: pg.rotate };
}
