/**
 * Find in document. Page text is extracted lazily (one page per task, through the pdf.js worker) and
 * cached as a normalised index; a query scans indexed pages in small time slices and streams the
 * count as results arrive, so the main thread is never blocked. Hits are highlighted only on pages
 * whose text layer exists (i.e. near the viewport).
 */
import { Emitter } from '../core/emitter';
import { buildPageText, findInPage, normalizeQuery, type FindOptions, type PageMatch, type PageText, type TextItemLike } from './text-index';
import type { Viewer } from './viewer';

export interface SearchState {
  query: string;
  total: number;
  /** 1-based index of the selected hit, 0 when none. */
  current: number;
  done: boolean;
}

const SLICE_MS = 8;

export class Search {
  readonly events = new Emitter<{ update: SearchState }>();
  private texts: (PageText | null)[] = [];
  private extracting = new Map<number, Promise<PageText>>();
  private results: (PageMatch[] | null)[] = [];
  private query = '';
  private rawQuery = '';
  private epoch = 0;
  private opts: FindOptions = {};
  private run = 0;
  private done = true;
  private sel: { page: number; idx: number } | null = null;
  private pendingScroll = false;
  private total = 0;
  private bgStarted = false;
  private destroyed = false;
  private offText: () => void;

  constructor(private viewer: Viewer) {
    this.offText = viewer.events.on('textlayer', ({ page }) => {
      this.paint(page);
      if (this.pendingScroll && this.sel?.page === page) this.scrollToSelection();
    });
  }

  reset(pageCount: number): void {
    this.texts = new Array(pageCount).fill(null);
    this.results = new Array(pageCount).fill(null);
    this.extracting.clear();
  }

  /**
   * The page list changed: `from[i]` is the old index of new page i (-1 = new page). Extracted text
   * follows its page; the active query is re-run.
   */
  remap(from: number[]): void {
    this.run++;
    this.epoch++;
    this.texts = from.map((i) => (i >= 0 ? (this.texts[i] ?? null) : null));
    this.results = new Array(from.length).fill(null);
    this.extracting.clear();
    this.sel = null;
    this.total = 0;
    if (this.bgStarted) {
      this.bgStarted = false;
      this.startBackgroundIndex();
    }
    if (this.rawQuery) this.find(this.rawQuery, this.opts);
  }

  /** Normalised text of a page, extracted once. */
  pageText(i: number): Promise<PageText> {
    const t = this.texts[i];
    if (t) return Promise.resolve(t);
    let p = this.extracting.get(i);
    if (!p) {
      const epoch = this.epoch;
      p = this.viewer
        .getPage(i)
        .then((pg) => pg.getTextContent())
        .then((tc) => {
          const items = tc.items.filter((it): it is TextItemLike & typeof it => 'str' in it) as TextItemLike[];
          const pt = buildPageText(items);
          pt.raw = '';
          // Ignore results for a page list that has since changed.
          if (epoch === this.epoch) {
            this.texts[i] = pt;
            this.extracting.delete(i);
          }
          return pt;
        });
      this.extracting.set(i, p);
    }
    return p;
  }

  /** Index all pages in the background while the viewer is idle (makes later finds instant). */
  startBackgroundIndex(): void {
    if (this.bgStarted) return;
    this.bgStarted = true;
    const step = async (i: number): Promise<void> => {
      if (this.destroyed || i >= this.texts.length) return;
      if (!this.viewer.isIdle()) {
        setTimeout(() => void step(i), 150);
        return;
      }
      try {
        await this.pageText(i);
      } catch {
        /* unreadable page text: skip */
      }
      setTimeout(() => void step(i + 1), 0);
    };
    setTimeout(() => void step(0), 300);
  }

  /** Start a search. Returns the number of hits found synchronously (all of them once text is indexed). */
  find(query: string, opts: FindOptions = {}): number {
    const run = ++this.run;
    const q = normalizeQuery(query, !!opts.caseSensitive);
    this.rawQuery = query;
    const prevPages = this.results.map((r, i) => (r?.length ? i : -1)).filter((i) => i >= 0);
    this.query = q;
    this.opts = opts;
    this.results = new Array(this.texts.length).fill(null);
    this.total = 0;
    this.sel = null;
    this.pendingScroll = false;
    for (const p of prevPages) this.paint(p);
    if (!q) {
      this.done = true;
      this.emit();
      return 0;
    }
    this.done = false;
    const n = this.texts.length;
    const start = this.viewer.current;
    // Search pages from the current one, wrapping, so the first hit shown is the nearest.
    const order: number[] = [];
    for (let k = 0; k < n; k++) order.push((start + k) % n);
    // Synchronous pass over pages that are already indexed.
    for (const p of order) {
      const t = this.texts[p];
      if (t) this.accept(p, findInPage(t, p, q, opts));
    }
    const syncCount = this.total;
    if (order.every((p) => this.results[p])) this.finish();
    else void this.continueAsync(run, order);
    this.emit();
    return syncCount;
  }

  private async continueAsync(run: number, order: number[]): Promise<void> {
    let sliceStart = performance.now();
    for (const p of order) {
      if (run !== this.run || this.destroyed) return;
      if (this.results[p]) continue;
      let t: PageText;
      try {
        t = await this.pageText(p);
      } catch {
        this.results[p] = [];
        continue;
      }
      if (run !== this.run) return;
      this.accept(p, findInPage(t, p, this.query, this.opts));
      if (performance.now() - sliceStart > SLICE_MS) {
        this.emit();
        await new Promise((r) => setTimeout(r, 0));
        sliceStart = performance.now();
      }
    }
    if (run === this.run) {
      this.finish();
      this.emit();
    }
  }

  private accept(page: number, hits: PageMatch[]): void {
    this.results[page] = hits;
    this.total += hits.length;
    if (hits.length && !this.sel) {
      this.sel = { page, idx: 0 };
      this.reveal();
    }
    this.paint(page);
  }

  private finish(): void {
    this.done = true;
  }

  next(): void {
    this.move(1);
  }

  prev(): void {
    this.move(-1);
  }

  private move(d: 1 | -1): void {
    if (!this.total) return;
    const n = this.results.length;
    let { page, idx } = this.sel ?? { page: this.viewer.current, idx: d > 0 ? -1 : 0 };
    const cur = this.results[page] ?? [];
    idx += d;
    if (idx < 0 || idx >= cur.length) {
      // Next page that has hits (wrapping).
      for (let k = 1; k <= n; k++) {
        const p = (page + d * k + n * 2) % n;
        const r = this.results[p];
        if (r?.length) {
          page = p;
          idx = d > 0 ? 0 : r.length - 1;
          break;
        }
      }
    }
    const old = this.sel?.page;
    this.sel = { page, idx };
    if (old != null && old !== page) this.paint(old);
    this.reveal();
    this.emit();
  }

  private reveal(): void {
    if (!this.sel) return;
    this.paint(this.sel.page);
    this.pendingScroll = true;
    const v = this.viewer.view(this.sel.page);
    if (v?.textReady) this.scrollToSelection();
    else this.viewer.goToPage(this.sel.page);
  }

  private scrollToSelection(): void {
    if (!this.sel) return;
    const el = this.viewer.view(this.sel.page)?.selectedHighlight();
    if (!el) return;
    this.pendingScroll = false;
    this.viewer.scrollIntoView(this.sel.page, el);
  }

  private paint(page: number): void {
    const v = this.viewer.view(page);
    if (!v) return;
    const r = this.results[page] ?? [];
    v.setHighlights(r, this.sel?.page === page ? this.sel.idx : -1);
  }

  /** 1-based global index of the selection. */
  private currentIndex(): number {
    if (!this.sel) return 0;
    let k = 0;
    for (let p = 0; p < this.sel.page; p++) k += this.results[p]?.length ?? 0;
    return k + this.sel.idx + 1;
  }

  state(): SearchState {
    return { query: this.query, total: this.total, current: this.currentIndex(), done: this.done };
  }

  private emit(): void {
    this.events.emit('update', this.state());
  }

  clear(): void {
    this.find('');
  }

  destroy(): void {
    this.destroyed = true;
    this.run++;
    this.offText();
    this.events.clear();
  }
}
