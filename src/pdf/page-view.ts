/**
 * One page in the scroll surface: a fixed-size placeholder that gets a canvas, a text layer and a
 * link layer only while it is near the viewport. Zoom changes stretch the existing canvas instantly
 * (CSS) and the viewer re-renders once zooming settles; the new canvas is swapped in when complete,
 * so there is never a blank flash. Text and links are laid out in % / CSS variables, so they follow
 * zoom without being rebuilt.
 */
import { h } from '../core/dom';
import { PDF_TO_CSS, outputScale } from './geometry';
import { TextLayer, RenderingCancelledException, AnnotationMode, type PDFPageProxy, type RenderTask } from './pdfjs';
import { segmentsByItem, type PageMatch } from './text-index';
import { pageAnnotations } from './annots/data';

export interface LinkTarget {
  url?: string;
  dest?: string | unknown[];
  rect: [number, number, number, number];
}

export interface DrawParams {
  zoom: number;
  /** View rotation added to the page's own /Rotate. */
  rotation: number;
  dpr: number;
  maxPixels: number;
}

export interface PageHooks {
  onLink(link: LinkTarget): void;
  /** Called after the text layer of this page has been (re)built. */
  onTextLayer(pv: PageView): void;
  /** The canvas is on screen (again): overlay layers (annotations, forms) attach or re-orient. */
  onLayers?(pv: PageView, page: PDFPageProxy, rot: number): void;
  /** Everything was released; overlay layers must detach. */
  onRelease?(pv: PageView): void;
  t(s: string): string;
}

/** Process-wide counter of live page canvases (perf tests read it). */
export const canvasStats = { live: 0, peak: 0 };

function isCancel(e: unknown): boolean {
  return e instanceof RenderingCancelledException || (e instanceof Error && /cancel/i.test(e.name + e.message));
}

export class PageView {
  readonly el: HTMLDivElement;
  private canvas: HTMLCanvasElement | null = null;
  private canvasKey = '';
  private pending: { key: string; task: RenderTask; canvas: HTMLCanvasElement; promise: Promise<void> } | null = null;
  private detail: { key: string; canvas: HTMLCanvasElement; task: RenderTask; shown: boolean } | null = null;
  private textDiv: HTMLDivElement | null = null;
  private textLayer: TextLayer | null = null;
  private textRot = -1;
  private textItems: string[] = [];
  private textDone = false;
  private linkDiv: HTMLDivElement | null = null;
  private links: LinkTarget[] | null = null;
  private matches: PageMatch[] = [];
  private selected = -1;
  private touched: number[] = [];
  private userUnit = 1;
  private gen = 0;
  /** Bumped to force a re-render with the same geometry (annotation visibility changed). */
  private rev = 0;
  /** Entry key of the page shown here (stable across page reorders). */
  key = -1;
  /** User rotation of this page, added to its /Rotate and the view rotation. */
  extraRotation = 0;
  /** Form widgets are drawn by the HTML form layer (pages of the opened file); otherwise painted. */
  htmlForms = true;
  index: number;

  constructor(index: number, private hooks: PageHooks) {
    this.index = index;
    this.el = h('div', {
      class: 'snx-pdf-page',
      'data-testid': 'pdf-page',
      'data-page-number': String(index + 1),
      role: 'region',
      'aria-label': hooks.t('Page') + ' ' + (index + 1),
    });
  }

  /** Position and size from the layout; cheap, called on every relayout. */
  place(x: number, y: number, w: number, h: number, zoom: number): void {
    const s = this.el.style;
    s.transform = `translate(${x}px, ${y}px)`;
    s.width = w + 'px';
    s.height = h + 'px';
    s.setProperty('--total-scale-factor', String(zoom * PDF_TO_CSS * this.userUnit));
  }

  setIndex(i: number): void {
    if (i === this.index) return;
    this.index = i;
    this.el.dataset['pageNumber'] = String(i + 1);
    this.el.setAttribute('aria-label', this.hooks.t('Page') + ' ' + (i + 1));
  }

  bumpRevision(): void {
    this.rev++;
  }

  setUserUnit(u: number): void {
    this.userUnit = u || 1;
  }

  get hasContent(): boolean {
    return !!(this.canvas || this.pending || this.textDiv);
  }

  get isRendering(): boolean {
    return !!this.pending;
  }

  /** True if the canvas is missing or was rendered for other parameters. */
  needsDraw(p: DrawParams, cssW: number, cssH: number): boolean {
    return this.keyFor(p, cssW, cssH) !== (this.pending?.key ?? this.canvasKey);
  }

  hasCanvas(): boolean {
    return !!this.canvas;
  }

  private keyFor(p: DrawParams, cssW: number, cssH: number): string {
    const os = outputScale(cssW, cssH, p.dpr, p.maxPixels);
    return `${p.zoom}|${p.rotation + this.extraRotation}|${os.toFixed(4)}|${this.rev}`;
  }

  /** Render the canvas, then the text and link layers. Resolves when the canvas is on screen. */
  async draw(page: PDFPageProxy, p: DrawParams, cssW: number, cssH: number): Promise<void> {
    const key = this.keyFor(p, cssW, cssH);
    if (this.pending?.key === key) return this.pending.promise;
    if (this.canvasKey === key && !this.pending) return;
    this.cancelRender();
    const gen = this.gen;
    const rot = (((page.rotate + this.extraRotation + p.rotation) % 360) + 360) % 360;
    const os = outputScale(cssW, cssH, p.dpr, p.maxPixels);
    const vp = page.getViewport({ scale: p.zoom * PDF_TO_CSS * os, rotation: rot });
    const canvas = h('canvas', { class: 'snx-pdf-canvas', 'aria-hidden': 'true' });
    canvas.width = Math.max(1, Math.floor(vp.width));
    canvas.height = Math.max(1, Math.floor(vp.height));
    canvasStats.live++;
    canvasStats.peak = Math.max(canvasStats.peak, canvasStats.live);
    // Form widgets are drawn as HTML inputs by the form layer, so the canvas leaves them out.
    const task = page.render({ canvas, viewport: vp, annotationMode: this.htmlForms ? AnnotationMode.ENABLE_FORMS : AnnotationMode.ENABLE });
    const promise = task.promise.then(
      () => {
        if (this.pending?.task !== task) return;
        this.pending = null;
        if (this.canvas) this.freeCanvas(this.canvas);
        this.canvas = canvas;
        this.canvasKey = key;
        this.el.prepend(canvas);
        this.el.classList.add('snx-pdf-rendered');
        if (gen === this.gen) {
          this.hooks.onLayers?.(this, page, rot);
          void this.buildLayers(page, rot);
        }
      },
      (e: unknown) => {
        if (this.pending?.task === task) this.pending = null;
        this.freeCanvas(canvas);
        if (!isCancel(e)) throw e;
      }
    );
    this.pending = { key, task, canvas, promise };
    return promise;
  }

  private freeCanvas(c: HTMLCanvasElement): void {
    // Zero-sizing makes Safari/Chrome actually release the backing store.
    c.width = 0;
    c.height = 0;
    c.remove();
    canvasStats.live--;
  }

  cancelRender(): void {
    if (!this.pending) return;
    const { task } = this.pending;
    this.pending = null;
    task.cancel();
  }

  /**
   * Sharp overlay for the visible part of a page whose main canvas had to be rendered below
   * devicePixelRatio (pixel cap at high zoom). `rect` is in page CSS px; positioned in % so it
   * stretches with the page during a zoom gesture until replaced.
   */
  async drawDetail(page: PDFPageProxy, p: DrawParams, cssW: number, cssH: number, rect: { x: number; y: number; w: number; h: number }): Promise<void> {
    const key = `${p.zoom}|${p.rotation}|${p.dpr}|${rect.x}|${rect.y}|${rect.w}|${rect.h}`;
    if (this.detail?.key === key) return;
    this.dropDetail();
    const rot = (((page.rotate + this.extraRotation + p.rotation) % 360) + 360) % 360;
    const d = p.dpr;
    const vp = page.getViewport({ scale: p.zoom * PDF_TO_CSS * d, rotation: rot, offsetX: -rect.x * d, offsetY: -rect.y * d });
    const canvas = h('canvas', { class: 'snx-pdf-detail', 'aria-hidden': 'true' });
    canvas.width = Math.max(1, Math.round(rect.w * d));
    canvas.height = Math.max(1, Math.round(rect.h * d));
    const cs = canvas.style;
    cs.left = (rect.x / cssW) * 100 + '%';
    cs.top = (rect.y / cssH) * 100 + '%';
    cs.width = (rect.w / cssW) * 100 + '%';
    cs.height = (rect.h / cssH) * 100 + '%';
    canvasStats.live++;
    canvasStats.peak = Math.max(canvasStats.peak, canvasStats.live);
    const task = page.render({ canvas, viewport: vp, annotationMode: this.htmlForms ? AnnotationMode.ENABLE_FORMS : AnnotationMode.ENABLE });
    const entry = { key, canvas, task, shown: false };
    this.detail = entry;
    try {
      await task.promise;
    } catch (e) {
      if (this.detail === entry) this.detail = null;
      if (canvas.width) this.freeCanvas(canvas);
      if (!isCancel(e)) throw e;
      return;
    }
    if (this.detail !== entry) return;
    entry.shown = true;
    (this.canvas ?? this.el.firstChild)?.after(canvas);
    if (!canvas.isConnected) this.el.prepend(canvas);
  }

  /** True if a detail overlay exists or is rendering. */
  hasDetail(): boolean {
    return !!this.detail;
  }

  dropDetail(): void {
    const d = this.detail;
    if (!d) return;
    this.detail = null;
    if (!d.shown) d.task.cancel();
    else this.freeCanvas(d.canvas);
  }

  /** Free everything except the placeholder (and the small cached link list). */
  release(): void {
    const had = this.hasContent;
    this.gen++;
    this.dropDetail();
    this.cancelRender();
    if (this.canvas) this.freeCanvas(this.canvas);
    this.canvas = null;
    this.canvasKey = '';
    this.textLayer?.cancel();
    this.textLayer = null;
    this.textDiv?.remove();
    this.textDiv = null;
    this.textRot = -1;
    this.textItems = [];
    this.textDone = false;
    this.touched = [];
    this.linkDiv?.remove();
    this.linkDiv = null;
    this.el.classList.remove('snx-pdf-rendered');
    if (had) this.hooks.onRelease?.(this);
  }

  private async buildLayers(page: PDFPageProxy, rot: number): Promise<void> {
    const gen = this.gen;
    if (this.textRot !== rot) {
      this.textLayer?.cancel();
      this.textDiv?.remove();
      const div = h('div', { class: 'snx-pdf-text textLayer' });
      this.textDiv = div;
      this.textRot = rot;
      this.textDone = false;
      this.touched = [];
      this.el.append(div);
      const viewport = page.getViewport({ scale: 1, rotation: rot });
      const tl = new TextLayer({ textContentSource: page.streamTextContent(), container: div, viewport });
      this.textLayer = tl;
      try {
        await tl.render();
      } catch (e) {
        if (!isCancel(e) && !(e instanceof Error && e.name === 'AbortException')) console.warn('[snx-pdf] text layer failed', e);
        return;
      }
      if (gen !== this.gen || this.textLayer !== tl) return;
      this.textItems = tl.textContentItemsStr.slice();
      this.textDone = true;
      this.applyHighlights();
      this.hooks.onTextLayer(this);
    }
    if (gen !== this.gen) return;
    await this.buildLinks(page, rot);
  }

  private async buildLinks(page: PDFPageProxy, rot: number): Promise<void> {
    const gen = this.gen;
    if (!this.links) {
      try {
        const annots = await pageAnnotations(page);
        this.links = annots
          .filter((a) => a.subtype === 'Link' && a.rect && (a.url || a.dest))
          .map((a) => ({ url: a.url, dest: a.dest ?? undefined, rect: a.rect as [number, number, number, number] }));
      } catch {
        this.links = [];
      }
    }
    if (gen !== this.gen || !this.links.length) return;
    if (this.linkDiv?.dataset['mainRotation'] === String(rot)) return;
    this.linkDiv?.remove();
    const [vx1, vy1, vx2, vy2] = page.view;
    const W = vx2 - vx1;
    const H = vy2 - vy1;
    const div = h('div', { class: 'snx-pdf-links', 'data-main-rotation': String(rot) });
    div.style.width = `calc(var(--total-scale-factor) * ${W}px)`;
    div.style.height = `calc(var(--total-scale-factor) * ${H}px)`;
    for (const link of this.links) {
      const [x1, y1, x2, y2] = link.rect;
      const left = Math.min(x1, x2);
      const top = Math.max(y1, y2);
      const a = h('a', {
        class: 'snx-pdf-link',
        'data-testid': 'pdf-link',
        title: link.url ?? this.hooks.t('Go to destination'),
        style: `left:${((left - vx1) / W) * 100}%;top:${((vy2 - top) / H) * 100}%;width:${(Math.abs(x2 - x1) / W) * 100}%;height:${(Math.abs(y2 - y1) / H) * 100}%`,
      });
      if (link.url && /^(https?:|mailto:)/i.test(link.url)) {
        a.href = link.url;
        a.target = '_blank';
        a.rel = 'noopener noreferrer nofollow';
      } else {
        a.href = '#';
        a.addEventListener('click', (e) => {
          e.preventDefault();
          this.hooks.onLink(link);
        });
      }
      div.append(a);
    }
    this.linkDiv = div;
    this.el.append(div);
  }

  /** Search highlights for this page. `selected` is an index into `matches` or -1. */
  setHighlights(matches: PageMatch[], selected: number): void {
    this.matches = matches;
    this.selected = selected;
    this.applyHighlights();
  }

  private applyHighlights(): void {
    const tl = this.textLayer;
    if (!tl || !this.textDone) return;
    const divs = tl.textDivs;
    for (const i of this.touched) if (divs[i]) divs[i].textContent = this.textItems[i] ?? '';
    this.touched = [];
    if (!this.matches.length) return;
    const segs = segmentsByItem(this.matches, (i) => this.textItems[i]?.length ?? 0);
    for (const [item, list] of segs) {
      const div = divs[item];
      const str = this.textItems[item];
      if (!div || str == null) continue;
      const frag = document.createDocumentFragment();
      let pos = 0;
      for (const s of list) {
        if (s.from > pos) frag.append(str.slice(pos, s.from));
        const from = Math.max(s.from, pos);
        if (s.to <= from) continue;
        const span = h('span', { class: 'snx-pdf-hl' + (s.match === this.selected ? ' selected' : '') }, str.slice(from, s.to));
        frag.append(span);
        pos = s.to;
      }
      if (pos < str.length) frag.append(str.slice(pos));
      div.replaceChildren(frag);
      this.touched.push(item);
    }
  }

  /** The highlighted element of the selected match, if laid out. */
  selectedHighlight(): HTMLElement | null {
    return this.textDiv?.querySelector<HTMLElement>('.snx-pdf-hl.selected') ?? null;
  }

  get textReady(): boolean {
    return this.textDone;
  }

  /** A snapshot of the current canvas for thumbnails (null if none). */
  currentCanvas(): HTMLCanvasElement | null {
    return this.canvas;
  }

  destroy(): void {
    this.release();
    this.el.remove();
  }
}
