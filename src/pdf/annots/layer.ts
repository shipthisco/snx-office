/**
 * Annotation overlay: one SVG per *live* page (the viewer's render window), attached when the page
 * gets its canvas and dropped when it is released. A store change repaints only the pages it names.
 * The SVG lives in the unrotated page frame (like the text layer) and scales with the page through
 * CSS, so zoom and scroll never touch it. Original annotations the user edited or deleted are hidden
 * from the pdf.js canvas through the document's annotation storage (see setHiddenIds).
 */
import { h } from '../../core/dom';
import { Emitter } from '../../core/emitter';
import { PDF_TO_CSS } from '../geometry';
import type { PageView } from '../page-view';
import type { PDFDocumentProxy, PDFPageProxy } from '../pdfjs';
import type { Viewer } from '../viewer';
import { pageAnnotations } from './data';
import { importPageAnnots } from './import';
import { canMove, canResize, type Annot } from './model';
import { renderAnnot, renderSelection, svgEl, type Space } from './render';
import type { AnnotStore } from './store';
import type { PageFrame } from './coords';

export interface Overlay {
  key: number;
  view: PageView;
  page: PDFPageProxy;
  rot: number;
  div: HTMLDivElement;
  svg: SVGSVGElement;
  space: Space;
  /** id → rendered group, for cheap per-annotation updates. */
  nodes: Map<string, SVGGElement>;
}

export interface LayerEvents {
  select: { id: string | null };
}

/**
 * pdf.js hides annotations whose ids are in the storage's `modifiedIds` (its own editor uses this to
 * hide originals being edited). We provide that set; the hash is part of pdf.js' render cache key.
 */
export function setHiddenIds(doc: PDFDocumentProxy, ids: Set<string>): void {
  const st = doc.annotationStorage as unknown as object;
  const value = { ids, hash: [...ids].sort().join(',') };
  try {
    Object.defineProperty(st, 'modifiedIds', { configurable: true, get: () => value });
  } catch {
    /* storage sealed: originals stay visible under our drawing */
  }
}

export class AnnotLayer {
  readonly events = new Emitter<LayerEvents>();
  readonly overlays = new Map<number, Overlay>();
  selected: string | null = null;
  private offs: (() => void)[] = [];
  private hiddenKeys = new Map<number, string>();
  private interactive = true;

  constructor(readonly viewer: Viewer, readonly store: AnnotStore) {
    this.offs.push(
      viewer.events.on('pagelayers', ({ view, page, rot }) => this.attach(view, page, rot)),
      viewer.events.on('pagerelease', ({ view }) => this.detach(view.key)),
      viewer.events.on('zoomchange', () => this.refreshSelection()),
      store.events.on('change', ({ pages, hidden }) => {
        for (const k of pages) this.paint(k);
        if (hidden) this.syncHidden();
        if (this.selected && !store.get(this.selected)) this.select(null);
      })
    );
  }

  setInteractive(on: boolean): void {
    this.interactive = on;
    if (!on) this.select(null);
  }

  private attach(view: PageView, page: PDFPageProxy, rot: number): void {
    const key = view.key;
    let o = this.overlays.get(key);
    if (o && o.div.isConnected && o.view === view) {
      if (o.rot !== rot) {
        o.rot = rot;
        o.div.dataset['mainRotation'] = String(rot);
      }
      return;
    }
    const [x1, y1, x2, y2] = page.view;
    const W = x2 - x1;
    const H = y2 - y1;
    const svg = svgEl('svg', { viewBox: `0 0 ${W} ${H}`, preserveAspectRatio: 'none', class: 'snx-pdf-annot-svg' });
    const div = h('div', { class: 'snx-pdf-annots', 'data-testid': 'pdf-annot-layer', 'data-main-rotation': String(rot) });
    div.style.width = `calc(var(--total-scale-factor) * ${W}px)`;
    div.style.height = `calc(var(--total-scale-factor) * ${H}px)`;
    div.append(svg);
    view.el.append(div);
    o = { key, view, page, rot, div, svg, space: { x0: x1, y1: y2 }, nodes: new Map() };
    this.overlays.set(key, o);
    this.paint(key);
    // Originals are editable on pages of the opened file (merged files keep theirs as painted).
    const src = this.viewer.entries.find((e) => e.key === key)?.src ?? 0;
    if (src === 0 && !this.store.isImported(key)) {
      void pageAnnotations(page).then((list) => this.store.importPage(key, importPageAnnots(list, key)));
    }
  }

  private detach(key: number): void {
    const o = this.overlays.get(key);
    if (!o) return;
    o.div.remove();
    this.overlays.delete(key);
  }

  /** Repaint one page's overlay (if live). */
  paint(key: number): void {
    const o = this.overlays.get(key);
    if (!o) return;
    const list = this.store.onPage(key);
    const seen = new Set<string>();
    for (const a of list) {
      seen.add(a.id);
      const g = renderAnnot(a, o.space);
      const old = o.nodes.get(a.id);
      if (old) old.replaceWith(g);
      else o.svg.append(g);
      o.nodes.set(a.id, g);
    }
    for (const [id, g] of o.nodes) {
      if (!seen.has(id)) {
        g.remove();
        o.nodes.delete(id);
      }
    }
    this.refreshSelection();
  }

  /** Recompute which originals pdf.js must hide, per source document, and re-render affected pages. */
  private syncHidden(): void {
    const hidden = this.store.hiddenSources();
    const perSrc = new Map<number, Set<string>>();
    const keys = new Set<number>();
    for (const [sid, key] of hidden) {
      const e = this.viewer.entries.find((x) => x.key === key);
      const src = e?.src ?? 0;
      if (!perSrc.has(src)) perSrc.set(src, new Set());
      perSrc.get(src)!.add(sid);
      keys.add(key);
    }
    for (const [key] of this.hiddenKeys) keys.add(key);
    this.hiddenKeys = new Map([...hidden].map(([sid, key]) => [key, sid]));
    for (const [src, doc] of this.viewer.sources) setHiddenIds(doc, perSrc.get(src) ?? new Set());
    this.viewer.entries.forEach((e, i) => {
      if (keys.has(e.key)) this.viewer.invalidate(i);
    });
  }

  select(id: string | null): void {
    if (id && !this.interactive) id = null;
    if (this.selected === id) return;
    this.selected = id;
    this.refreshSelection();
    this.events.emit('select', { id });
  }

  refreshSelection(): void {
    for (const o of this.overlays.values()) {
      o.svg.querySelector('.snx-pdf-annot-sel')?.remove();
      o.svg.querySelector('.snx-pdf-annot.selected')?.classList.remove('selected');
    }
    const a = this.selected ? this.store.get(this.selected) : undefined;
    if (!a) return;
    const o = this.overlays.get(a.page);
    if (!o) return;
    o.svg.append(renderSelection(a, o.space, this.unitOf(o), canResize(a)));
    o.nodes.get(a.id)?.classList.add('selected');
  }

  /** PDF units per CSS px on this page. */
  unitOf(o: Overlay): number {
    const ppu = this.viewer.zoom * PDF_TO_CSS * (o.page.userUnit || 1);
    return 1 / ppu;
  }

  frame(o: Overlay): PageFrame {
    const b = o.view.el.getBoundingClientRect();
    const v = o.page.view;
    return { view: [v[0], v[1], v[2], v[3]], rot: o.rot, box: { left: b.left, top: b.top, width: b.width, height: b.height } };
  }

  overlayAt(target: EventTarget | null): Overlay | null {
    const el = (target as Element | null)?.closest?.('.snx-pdf-page') as HTMLElement | null;
    if (!el) return null;
    for (const o of this.overlays.values()) if (o.view.el === el) return o;
    return null;
  }

  /** Overlay whose page box contains the client point. */
  overlayAtPoint(cx: number, cy: number): Overlay | null {
    for (const o of this.overlays.values()) {
      const b = o.view.el.getBoundingClientRect();
      if (cx >= b.left && cx <= b.right && cy >= b.top && cy <= b.bottom) return o;
    }
    return null;
  }

  canMove(a: Annot): boolean {
    return this.interactive && canMove(a);
  }

  /** Scroll to an annotation's page and select it. */
  reveal(id: string): void {
    const a = this.store.get(id);
    if (!a) return;
    const i = this.viewer.entries.findIndex((e) => e.key === a.page);
    if (i < 0) return;
    void this.viewer.getPage(i).then((pg) => {
      const top = pg.view[3] - a.rect[3];
      const unitPx = this.viewer.zoom * PDF_TO_CSS * (pg.userUnit || 1);
      const rot = this.viewer.sizes[i]?.rotate ?? 0;
      this.viewer.goToPage(i, rot % 360 === 0 ? Math.max(0, top * unitPx - 60) : 0);
      this.select(id);
    });
  }

  destroy(): void {
    this.offs.forEach((f) => f());
    for (const o of this.overlays.values()) o.div.remove();
    this.overlays.clear();
    this.events.clear();
  }
}
