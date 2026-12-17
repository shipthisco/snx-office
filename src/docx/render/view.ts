/**
 * The scrolling page column. Every laid-out page has a cheap placeholder (a white box of the right size); only
 * pages near the viewport get content DOM, which is dropped again when they scroll far away. Zoom is a CSS
 * transform on the page layer with the scroll area sized to the scaled extent. Overlays (find highlights,
 * selection, caret) live in a per-page layer above the content and never cause content re-rendering.
 */
import type { LayoutEngine, PageLayout } from '../layout';
import { renderPageContent, type LineCache, type PageDomEnv } from './page-dom';

export interface OverlayRect {
  x: number;
  y: number;
  w: number;
  h: number;
  cls: string;
  /** Sets --snx-mark on the rectangle, for a class that paints in the caller's colour. */
  color?: string;
}

/** Produces overlay rectangles (page coordinates) for a page. */
export type OverlayProvider = (page: PageLayout) => OverlayRect[];

interface PageRec {
  el: HTMLDivElement;
  content: HTMLDivElement;
  overlay: HTMLDivElement;
  top: number;
  left: number;
  w: number;
  h: number;
  /** The layout drawn into `content` (null = placeholder only). */
  drawn: PageLayout | null;
  number: number;
  numPages: number;
  lines?: LineCache;
}

const GAP = 16;
/** Extra pages rendered above/below the viewport, and the distance (in pages) after which content is dropped. */
const RENDER_MARGIN = 1;
const DROP_MARGIN = 4;

export class DocView {
  readonly scroll: HTMLDivElement;
  readonly sizer: HTMLDivElement;
  readonly layer: HTMLDivElement;
  private recs: PageRec[] = [];
  private zoom = 1;
  private layerW = 0;
  private totalH = GAP;
  private providers: OverlayProvider[] = [];
  private viewListeners: (() => void)[] = [];
  /** Extra width right of the pages (comment balloons). */
  private gutter = 0;
  private rafId = 0;
  private destroyed = false;
  /** Called after visible pages changed (scroll, zoom, layout). */
  onViewChange: (() => void) | null = null;
  /** Called after a page's content DOM was (re)built. */
  onPageRendered: ((index: number, content: HTMLElement) => void) | null = null;

  constructor(private engine: LayoutEngine, private env: PageDomEnv, host: HTMLElement) {
    const d = host.ownerDocument;
    this.scroll = d.createElement('div');
    this.scroll.className = 'snx-docx-scroll';
    this.scroll.tabIndex = 0;
    this.scroll.dataset['testid'] = 'docx-scroll';
    this.scroll.setAttribute('role', 'document');
    this.sizer = d.createElement('div');
    this.sizer.className = 'snx-docx-sizer';
    this.layer = d.createElement('div');
    this.layer.className = 'snx-docx-layer';
    this.sizer.append(this.layer);
    this.scroll.append(this.sizer);
    host.append(this.scroll);
    this.scroll.addEventListener('scroll', this.onScroll, { passive: true });
  }

  // ------------------------------------------------------------------ public API

  getZoom(): number {
    return this.zoom;
  }

  /** Set zoom keeping the document point at the viewport centre fixed. */
  setZoom(z: number): void {
    z = Math.min(5, Math.max(0.1, z));
    if (z === this.zoom) return;
    const s = this.scroll;
    const cy = (s.scrollTop + s.clientHeight / 2) / this.zoom;
    const cx = (s.scrollLeft + s.clientWidth / 2) / this.zoom;
    this.zoom = z;
    this.applySize();
    s.scrollTop = Math.max(0, cy * z - s.clientHeight / 2);
    s.scrollLeft = Math.max(0, cx * z - s.clientWidth / 2);
    this.renderVisible();
  }

  /** Zoom that fits the widest page (or a whole page) in the viewport. */
  fitZoom(mode: 'width' | 'page'): number {
    const s = this.scroll;
    const w = this.layerW || 816 + 2 * GAP;
    const zw = Math.max(0.1, (s.clientWidth - 4) / w);
    if (mode === 'width') return zw;
    const p = this.engine.pages[0];
    const h = (p?.height ?? 1056) + 2 * GAP;
    return Math.min(zw, Math.max(0.1, (s.clientHeight - 4) / h));
  }

  /** Bring the DOM in line with the engine's pages (pages before `from` are known to be unchanged). */
  sync(from = 0): void {
    const pages = this.engine.pages;
    const d = this.scroll.ownerDocument;
    // Remove pages that no longer exist.
    while (this.recs.length > pages.length) this.recs.pop()!.el.remove();
    let maxW = 0;
    for (const p of pages) if (p.width > maxW) maxW = p.width;
    const layerW = maxW + 2 * GAP + this.gutter;
    const widthChanged = layerW !== this.layerW;
    this.layerW = layerW;
    const start = widthChanged ? 0 : Math.min(from, this.recs.length);
    const before = start > 0 ? this.recs[start - 1] : undefined;
    let top = before ? before.top + before.h + GAP : GAP;
    for (let i = start; i < pages.length; i++) {
      const p = pages[i];
      let r = this.recs[i];
      if (!r) {
        const el = d.createElement('div');
        el.className = 'snx-docx-page';
        el.dataset['testid'] = 'docx-page';
        const content = d.createElement('div');
        content.className = 'snx-docx-content';
        const overlay = d.createElement('div');
        overlay.className = 'snx-docx-overlay';
        el.append(content, overlay);
        this.layer.append(el);
        r = { el, content, overlay, top: -1, left: -1, w: 0, h: 0, drawn: null, number: 0, numPages: 0 };
        this.recs[i] = r;
      }
      r.el.dataset['page'] = String(i);
      const left = (layerW - this.gutter - p.width) / 2;
      if (r.top !== top || r.left !== left || r.w !== p.width || r.h !== p.height) {
        r.top = top;
        r.left = left;
        r.w = p.width;
        r.h = p.height;
        r.el.style.cssText = `left:${left}px;top:${top}px;width:${p.width}px;height:${p.height}px;`;
      }
      top += p.height + GAP;
    }
    this.totalH = this.recs.length ? this.recs[this.recs.length - 1].top + this.recs[this.recs.length - 1].h + GAP : GAP;
    this.applySize();
    this.renderVisible();
  }

  /** Re-run overlay providers on rendered pages (after a find, selection change...). */
  refreshOverlays(): void {
    this.recs.forEach((r, i) => {
      if (r.drawn) this.paintOverlay(i, r);
    });
  }

  addOverlay(p: OverlayProvider): () => void {
    this.providers.push(p);
    return () => {
      this.providers = this.providers.filter((x) => x !== p);
    };
  }

  /** Reserve `px` to the right of the pages (e.g. for comment balloons). */
  setGutter(px: number): void {
    if (px === this.gutter) return;
    this.gutter = px;
    this.layerW = -1;
    this.sync(0);
  }

  /** Called after every visible-page update (scroll, zoom, layout). */
  addViewListener(fn: () => void): () => void {
    this.viewListeners.push(fn);
    return () => {
      this.viewListeners = this.viewListeners.filter((x) => x !== fn);
    };
  }

  /** Layer-space box of a laid-out page. */
  pageBox(page: number): { left: number; top: number; w: number; h: number } | null {
    const r = this.recs[page];
    return r ? { left: r.left, top: r.top, w: r.w, h: r.h } : null;
  }

  /** Index range [first, last] of pages intersecting the viewport (laid-out pages only). */
  visibleRange(): [number, number] {
    const s = this.scroll;
    const y0 = s.scrollTop / this.zoom;
    const y1 = (s.scrollTop + Math.max(1, s.clientHeight)) / this.zoom;
    return [this.pageAtY(y0), this.pageAtY(y1)];
  }

  /** The page under a layer-space y (nearest page when in a gap). */
  pageAtY(y: number): number {
    const r = this.recs;
    if (!r.length) return 0;
    let lo = 0;
    let hi = r.length - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (r[mid].top - GAP / 2 <= y) lo = mid;
      else hi = mid - 1;
    }
    return lo;
  }

  /** Page index and page coordinates (px) for a client point. */
  clientToPage(clientX: number, clientY: number): { page: number; x: number; y: number } | null {
    if (!this.recs.length) return null;
    const rect = this.layer.getBoundingClientRect();
    const lx = (clientX - rect.left) / this.zoom;
    const ly = (clientY - rect.top) / this.zoom;
    const i = this.pageAtY(ly);
    const r = this.recs[i];
    return { page: i, x: lx - r.left, y: ly - r.top };
  }

  /** Client coordinates of a page point. */
  pageToClient(page: number, x: number, y: number): { x: number; y: number } | null {
    const r = this.recs[page];
    if (!r) return null;
    const rect = this.layer.getBoundingClientRect();
    return { x: rect.left + (r.left + x) * this.zoom, y: rect.top + (r.top + y) * this.zoom };
  }

  /** Scroll so that a page rectangle is visible (with a margin), only if it is not already. */
  scrollIntoView(page: number, x: number, y: number, h: number, margin = 40): void {
    const r = this.recs[page];
    if (!r) return;
    const s = this.scroll;
    const top = (r.top + y) * this.zoom;
    const bot = (r.top + y + h) * this.zoom;
    if (top < s.scrollTop + margin) s.scrollTop = Math.max(0, top - margin);
    else if (bot > s.scrollTop + s.clientHeight - margin) s.scrollTop = bot - s.clientHeight + margin;
    const lx = (r.left + x) * this.zoom;
    if (lx < s.scrollLeft || lx > s.scrollLeft + s.clientWidth) s.scrollLeft = Math.max(0, lx - s.clientWidth / 2);
    this.renderVisible();
  }

  scrollToPage(page: number): void {
    const r = this.recs[page];
    if (!r) return;
    this.scroll.scrollTop = Math.max(0, (r.top - GAP / 2) * this.zoom);
    this.renderVisible();
  }

  /** The page element / overlay element of a rendered page (for editors drawing their own carets). */
  pageElement(page: number): HTMLElement | null {
    return this.recs[page]?.el ?? null;
  }
  overlayElement(page: number): HTMLElement | null {
    return this.recs[page]?.overlay ?? null;
  }
  isRendered(page: number): boolean {
    return !!this.recs[page]?.drawn;
  }

  /** Render pages near the viewport; drop content of far-away pages. */
  renderVisible(): void {
    if (this.destroyed || !this.recs.length) return;
    const [a, b] = this.visibleRange();
    const r0 = Math.max(0, a - RENDER_MARGIN);
    const r1 = Math.min(this.recs.length - 1, b + RENDER_MARGIN);
    const pages = this.engine.pages;
    const total = pages.length;
    for (let i = r0; i <= r1; i++) {
      const r = this.recs[i];
      const p = pages[i];
      if (!p) continue;
      const stale = r.drawn !== p || (p.hasPageFields && (r.number !== p.number || r.numPages !== total));
      if (!stale) continue;
      r.lines = renderPageContent(p, r.content, this.env, r.drawn ? r.lines : undefined);
      r.drawn = p;
      r.number = p.number;
      r.numPages = total;
      this.paintOverlay(i, r);
      this.onPageRendered?.(i, r.content);
    }
    for (let i = 0; i < this.recs.length; i++) {
      if (i >= a - DROP_MARGIN && i <= b + DROP_MARGIN) continue;
      const r = this.recs[i];
      if (r.drawn) {
        r.content.replaceChildren();
        r.overlay.replaceChildren();
        r.drawn = null;
        r.lines = undefined;
      }
    }
    this.onViewChange?.();
    for (const f of this.viewListeners) f();
  }

  destroy(): void {
    this.destroyed = true;
    if (this.rafId && typeof cancelAnimationFrame === "function") cancelAnimationFrame(this.rafId);
    this.scroll.removeEventListener('scroll', this.onScroll);
    this.scroll.remove();
    this.recs = [];
  }

  // ------------------------------------------------------------------ internals

  private onScroll = (): void => {
    if (this.rafId) return;
    this.rafId = requestAnimationFrame(() => {
      this.rafId = 0;
      this.renderVisible();
    });
  };

  private applySize(): void {
    const z = this.zoom;
    this.layer.style.width = this.layerW + 'px';
    this.layer.style.height = this.totalH + 'px';
    this.layer.style.transform = z === 1 ? '' : `scale(${z})`;
    this.sizer.style.width = Math.ceil(this.layerW * z) + 'px';
    this.sizer.style.height = Math.ceil(this.totalH * z) + 'px';
  }

  private paintOverlay(i: number, r: PageRec): void {
    const p = this.engine.pages[i];
    if (!p) return;
    const d = r.overlay.ownerDocument;
    const frag = d.createDocumentFragment();
    for (const prov of this.providers) {
      for (const o of prov(p)) {
        const el = d.createElement('div');
        el.className = o.cls;
        el.style.cssText = `left:${o.x}px;top:${o.y}px;width:${o.w}px;height:${o.h}px;`;
        if (o.color) el.style.setProperty('--snx-mark', o.color);
        frag.append(el);
      }
    }
    r.overlay.replaceChildren(frag);
  }
}
