/**
 * DocxViewer: the view-capable OfficeEditor for .docx — load, paginated rendering, zoom, find, print, status bar,
 * save. Editing builds on it: apply model edits, then call `relayout(changes)`; draw carets/selections with
 * `view.addOverlay` or `view.overlayElement`, and map positions with the functions in ../layout/positions.
 */
import type { DocKind, EditorEvents, EditorMode, EditorOptions, OfficeEditor } from '../../core/types';
import { MIME } from '../../core/types';
import { Emitter } from '../../core/emitter';
import { UndoManager } from '../../core/undo';
import { Toolbar } from '../../core/toolbar';
import { h } from '../../core/dom';
import type { Change, DocxDocument, Inline } from '../model';
import { fileBlocks, paragraphs, plainText } from '../model';
import { readDocx, writeDocx, docToHtml, blocksToText } from '../io';
import { LayoutEngine, defaultMeasurer, type LayoutUpdate, type Measurer } from '../layout';
import { DocView } from './view';
import { ImageStore } from './images';
import { FindState, findInDocument, type FindOptions } from './find';
import { printDocument } from './print';
import type { PageDomEnv } from './page-dom';
import css from './docx.css?inline';

export const DOCX_CSS = css;

export function injectDocxCss(d: Document): void {
  if (d.head.querySelector('style[data-snx-office="docx"]')) return;
  const s = d.createElement('style');
  s.dataset['snxOffice'] = 'docx';
  s.textContent = css;
  d.head.append(s);
}

export interface DocxViewerOptions extends EditorOptions {
  /** Text measurer (tests inject a deterministic one). */
  measurer?: Measurer;
}

const ZOOMS = ['0.5', '0.75', '1', '1.25', '1.5', '2'];
const ICON_PRINT =
  '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M4 6V2h8v4M4 12H2.5V6.5h11V12H12M4 9.5h8V14H4z"/></svg>';

export class DocxViewer implements OfficeEditor {
  readonly kind: DocKind = 'docx';
  doc: DocxDocument | null = null;
  engine: LayoutEngine | null = null;
  view: DocView | null = null;
  images: ImageStore | null = null;
  readonly find_ = new FindState();
  readonly undoManager = new UndoManager();
  readonly emitter = new Emitter<EditorEvents>();
  readonly root: HTMLElement;
  /** Outer element holding toolbar, page area and status bar. */
  readonly app: HTMLElement;
  readonly toolbar: Toolbar;
  readonly statusbar: HTMLElement;
  /** Load timings (ms) of the last load(): parse, first layout, first paint. */
  metrics = { read: 0, layout: 0, paint: 0 };
  protected mode: EditorMode;
  protected t: (s: string) => string;
  private statusPage: HTMLElement;
  private statusWords: HTMLElement;
  private statusZoom: HTMLElement;
  /** The page in view and the number of pages, as last told to the host. */
  private at = { page: 0, pages: 0 };
  private findInput: HTMLInputElement;
  private findCount: HTMLElement;
  private wordTimer: ReturnType<typeof setTimeout> | null = null;
  private statusRaf = 0;
  private findTimer: ReturnType<typeof setTimeout> | null = null;
  private lastFind: { q: string; opts: FindOptions } = { q: '', opts: {} };
  private destroyed = false;

  constructor(readonly host: HTMLElement, readonly options: DocxViewerOptions = {}) {
    this.t = options.t ?? ((s) => s);
    this.mode = options.mode ?? 'edit';
    const t = this.t;
    this.toolbar = new Toolbar(t);
    this.toolbar.group([
      { id: 'zoom-out', label: 'Zoom out', icon: '−', run: () => this.setZoom(this.getZoom() / 1.25) },
      {
        id: 'zoom',
        label: 'Zoom',
        width: 96,
        options: [...ZOOMS.map((z) => ({ value: z, label: Math.round(Number(z) * 100) + '%' })), { value: 'width', label: 'Fit width' }, { value: 'page', label: 'Fit page' }],
        run: (v) => this.setZoom(v === 'width' || v === 'page' ? (this.view?.fitZoom(v) ?? 1) : Number(v)),
      },
      { id: 'zoom-in', label: 'Zoom in', icon: '+', run: () => this.setZoom(this.getZoom() * 1.25) },
    ]);
    this.toolbar.group([{ id: 'print', label: 'Print', icon: ICON_PRINT, run: () => this.print() }]);
    for (const [id, tid] of [['zoom-out', 'docx-zoom-out'], ['zoom', 'docx-zoom'], ['zoom-in', 'docx-zoom-in'], ['print', 'docx-print']]) {
      this.toolbar.get(id)?.setAttribute('data-testid', tid);
    }
    this.findInput = h('input', { type: 'search', placeholder: t('Find in document'), 'aria-label': t('Find in document'), 'data-testid': 'docx-find-input' });
    this.findCount = h('span', { class: 'snx-docx-findcount', 'data-testid': 'docx-find-count', 'aria-live': 'polite' });
    const prev = h('button', { type: 'button', class: 'snx-tb-btn', title: t('Previous match'), 'aria-label': t('Previous match'), 'data-testid': 'docx-find-prev' }, '‹');
    const next = h('button', { type: 'button', class: 'snx-tb-btn', title: t('Next match'), 'aria-label': t('Next match'), 'data-testid': 'docx-find-next' }, '›');
    prev.addEventListener('click', () => this.findStep(-1));
    next.addEventListener('click', () => this.findStep(1));
    this.findInput.addEventListener('input', () => {
      if (this.findTimer) clearTimeout(this.findTimer);
      this.findTimer = setTimeout(() => this.find(this.findInput.value), 150);
    });
    this.findInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        if (this.lastFind.q !== this.findInput.value) this.find(this.findInput.value);
        else this.findStep(e.shiftKey ? -1 : 1);
      } else if (e.key === 'Escape') {
        this.findInput.value = '';
        this.find('');
        this.view?.scroll.focus();
      }
    });
    this.toolbar.el.append(h('div', { class: 'snx-docx-findbar' }, this.findInput, prev, this.findCount, next));

    this.statusPage = h('span', { class: 'snx-docx-status-page', 'data-testid': 'docx-status-page' });
    this.statusWords = h('span', { class: 'snx-docx-status-words', 'data-testid': 'docx-status-words' });
    this.statusZoom = h('span', { class: 'snx-docx-status-zoom', 'data-testid': 'docx-status-zoom' });
    this.statusbar = h('div', { class: 'snx-statusbar', 'data-testid': 'docx-status', role: 'status' }, this.statusPage, this.statusWords, h('span', { class: 'spacer' }), this.statusZoom);

    this.root = h('div', { class: 'snx-docx-root' });
    // Own full-height flex column: hosts may be display:block (the <snx-office> element sets that inline).
    this.app = h('div', { class: 'snx-docx-app' }, ...(options.hideToolbar ? [this.root] : [this.toolbar.el, this.root, this.statusbar]));
    host.append(this.app);
    this.toolbar.setValue('zoom', '1');
    host.dataset['mode'] = this.mode;
    host.addEventListener('keydown', this.onKey);
  }

  // ------------------------------------------------------------------ OfficeEditor

  async load(data: ArrayBuffer | Uint8Array): Promise<void> {
    const t0 = performance.now();
    let doc: DocxDocument;
    try {
      doc = readDocx(data);
    } catch (cause) {
      const message = cause instanceof Error ? cause.message : String(cause);
      this.emitter.emit('error', { message, cause });
      throw cause;
    }
    this.metrics.read = performance.now() - t0;
    this.setDocument(doc);
    this.metrics.paint = performance.now() - t0;
    this.emitter.emit('ready', { kind: 'docx' });
  }

  /** Show a model (also used after programmatic creation, e.g. a new blank document). */
  setDocument(doc: DocxDocument): void {
    this.teardownDoc();
    this.doc = doc;
    this.at = { page: 0, pages: 0 };
    this.undoManager.clear();
    const engine = new LayoutEngine(doc, { measurer: this.options.measurer ?? defaultMeasurer() });
    this.engine = engine;
    this.images = new ImageStore(doc);
    const env = this.domEnv();
    const view = new DocView(engine, env, this.root);
    this.view = view;
    view.addOverlay((p) => this.find_.overlay(engine, p));
    view.onViewChange = () => this.updateStatus();
    engine.onUpdate = (u) => this.onLayout(u);
    view.scroll.addEventListener('click', this.onClick);
    const t1 = performance.now();
    // First screen synchronously: enough pages to fill the viewport, then the rest in the background.
    engine.ensure(this.pagesForViewport());
    this.metrics.layout = performance.now() - t1;
    view.sync(0);
    engine.schedule();
    this.scheduleWordCount(0);
  }

  async save(): Promise<Uint8Array> {
    if (!this.doc) throw new Error('No document loaded');
    const bytes = writeDocx(this.doc);
    this.undoManager.markSaved();
    this.emitter.emit('change', { dirty: false });
    this.emitter.emit('save', { bytes, mime: MIME.docx, fileName: this.options.fileName ?? 'document.docx' });
    return bytes;
  }

  async export(format: string): Promise<Uint8Array | string> {
    if (!this.doc) throw new Error('No document loaded');
    const f = format.toLowerCase();
    if (f === 'html') return docToHtml(this.doc, {});
    if (f === 'txt' || f === 'text') return blocksToText(fileBlocks(this.doc.body.blocks));
    if (f === 'docx') return writeDocx(this.doc);
    if (f === 'pdf') {
      if (!this.engine || !this.images) throw new Error('No document loaded');
      // pdf-lib is loaded on demand: it is not needed to view or edit.
      const { exportPdf } = await import('./pdf-export');
      return exportPdf(this.engine, this.images, { title: this.options.fileName?.replace(/\.docx$/i, '') });
    }
    if (f === 'print') {
      this.print();
      return '';
    }
    throw new Error(`Unsupported export format: ${format}`);
  }

  setMode(mode: EditorMode): void {
    this.mode = mode;
    this.host.dataset['mode'] = mode;
  }

  getMode(): EditorMode {
    return this.mode;
  }

  isDirty(): boolean {
    return !this.undoManager.isSaved();
  }

  undo(): void {
    if (this.mode === 'edit') this.undoManager.undo();
  }

  redo(): void {
    if (this.mode === 'edit') this.undoManager.redo();
  }

  print(): void {
    if (!this.engine || !this.images) return;
    printDocument(this.engine, this.domEnv(), css, this.options.fileName ?? 'document');
  }

  setZoom(zoom: number): void {
    this.view?.setZoom(zoom);
    const z = this.getZoom();
    const v = ZOOMS.find((x) => Math.abs(Number(x) - z) < 0.001);
    this.toolbar.setValue('zoom', v ?? '');
    this.updateStatus();
  }

  getZoom(): number {
    return this.view?.getZoom() ?? 1;
  }

  find(query: string, opts: FindOptions = {}): number {
    if (!this.doc || !this.engine || !this.view) return 0;
    this.lastFind = { q: query, opts };
    if (this.findInput.value !== query) this.findInput.value = query;
    this.find_.set(findInDocument(this.doc, query, opts));
    this.view.refreshOverlays();
    this.updateFindCount();
    if (this.find_.matches.length) this.reveal(this.find_.matches[0].para, this.find_.matches[0].from);
    return this.find_.matches.length;
  }

  goToPage(page: number): void {
    this.engine?.ensure(page + 1);
    this.view?.scrollToPage(page - 1);
  }

  /** Move to the next (+1) or previous (-1) match. */
  findStep(dir: 1 | -1): void {
    const n = this.find_.matches.length;
    if (!n) return;
    this.find_.current = (this.find_.current + dir + n) % n;
    this.view?.refreshOverlays();
    this.updateFindCount();
    const m = this.find_.matches[this.find_.current];
    this.reveal(m.para, m.from);
  }

  destroy(): void {
    if (this.destroyed) return;
    this.destroyed = true;
    this.host.removeEventListener('keydown', this.onKey);
    this.teardownDoc();
    if (this.statusRaf) cancelAnimationFrame(this.statusRaf);
    if (this.wordTimer) clearTimeout(this.wordTimer);
    if (this.findTimer) clearTimeout(this.findTimer);
    this.app.remove();
    this.emitter.clear();
  }

  on<K extends keyof EditorEvents>(type: K, fn: (e: EditorEvents[K]) => void): () => void {
    const off = this.emitter.on(type, fn);
    // The first page is shown before the host gets the editor, so a new listener is told where the view is.
    if (type === 'page' && this.at.pages) (fn as (e: EditorEvents['page']) => void)(this.at);
    return off;
  }

  // ------------------------------------------------------------------ for editing layers

  /** Re-lay out after model changes: visible pages synchronously, the rest in the background. */
  relayout(changes: Change[]): void {
    const engine = this.engine;
    const view = this.view;
    if (!engine || !view) return;
    // Page size/margins/header references change every page of a section: re-paginate (paragraph layouts that
    // still fit the new column width are reused from the cache).
    if (changes.some((c) => c.kind === 'section')) engine.relayout();
    engine.invalidate(changes);
    const [, last] = view.visibleRange();
    engine.ensure(last + 2);
    engine.schedule();
    this.scheduleWordCount(500);
    if (this.lastFind.q) {
      // Matches move with the text; re-search once typing pauses (a search is O(document)).
      if (this.findTimer) clearTimeout(this.findTimer);
      this.findTimer = setTimeout(() => {
        this.findTimer = null;
        if (!this.doc || !this.view) return;
        const cur = this.find_.current;
        this.find_.set(findInDocument(this.doc, this.lastFind.q, this.lastFind.opts));
        if (cur >= 0 && cur < this.find_.matches.length) this.find_.current = cur;
        this.updateFindCount();
        this.view.refreshOverlays();
      }, 300);
    }
  }

  /** Pages currently intersecting the viewport. */
  currentPage(): number {
    if (!this.view) return 0;
    const s = this.view.scroll;
    return this.view.pageAtY((s.scrollTop + s.clientHeight / 2) / this.getZoom());
  }

  // ------------------------------------------------------------------ internals

  protected domEnv(): PageDomEnv {
    const engine = this.engine!;
    return {
      images: this.images!,
      numPages: () => engine.pages.length,
      sectionPages: (section) => engine.pages.reduce((n, p) => n + (p.section === section ? 1 : 0), 0),
    };
  }

  private pagesForViewport(): number {
    const hgt = this.root.clientHeight || 900;
    return Math.max(2, Math.ceil(hgt / 1056) + 1);
  }

  private onLayout(u: LayoutUpdate): void {
    this.view?.sync(u.from);
    // Reading the scroll position forces a reflow: refresh the status bar once per frame, not inside a keystroke.
    if (this.statusRaf || typeof requestAnimationFrame !== 'function') {
      if (!this.statusRaf) this.updateStatus();
      return;
    }
    this.statusRaf = requestAnimationFrame(() => {
      this.statusRaf = 0;
      this.updateStatus();
    });
  }

  private teardownDoc(): void {
    this.engine?.destroy();
    if (this.view) {
      this.view.scroll.removeEventListener('click', this.onClick);
      this.view.destroy();
    }
    this.images?.destroy();
    this.engine = null;
    this.view = null;
    this.images = null;
    this.doc = null;
    this.find_.clear();
  }

  /** Scroll a place in the text into view; the caret stays where it is. */
  reveal(para: string, offset: number): void {
    const engine = this.engine;
    if (!engine || !this.view) return;
    const f = engine.flatOf(para);
    if (f >= 0) engine.ensureFlat(f);
    const hit = findLineFor(engine, para, offset);
    if (hit) this.view.scrollIntoView(hit.page, hit.x, hit.y, hit.h, 80);
  }

  private updateFindCount(): void {
    const n = this.find_.matches.length;
    this.findCount.textContent = this.lastFind.q ? (n ? `${this.find_.current + 1} / ${n}` : this.t('No matches')) : '';
  }

  private updateStatus(): void {
    const engine = this.engine;
    if (!engine) return;
    const total = engine.pages.length;
    const cur = Math.min(total, this.currentPage() + 1);
    this.statusPage.textContent = `${this.t('Page')} ${cur} ${this.t('of')} ${total}${engine.done ? '' : '…'}`;
    this.statusZoom.textContent = Math.round(this.getZoom() * 100) + '%';
    // Told once the pages are laid out: the count is only right then.
    if (!engine.done || (cur === this.at.page && total === this.at.pages)) return;
    this.at = { page: cur, pages: total };
    this.emitter.emit('page', this.at);
  }

  private scheduleWordCount(delay: number): void {
    if (this.options.hideToolbar) return;
    if (this.wordTimer) clearTimeout(this.wordTimer);
    this.wordTimer = setTimeout(() => {
      this.wordTimer = null;
      if (!this.doc) return;
      let words = 0;
      for (const p of paragraphs(this.doc.body.blocks)) {
        const m = plainText(p.inlines).match(/\S+/g);
        if (m) words += m.length;
      }
      this.statusWords.textContent = `${words.toLocaleString()} ${this.t(words === 1 ? 'word' : 'words')}`;
    }, delay);
  }

  private onClick = (e: MouseEvent): void => {
    const a = (e.target as HTMLElement | null)?.closest?.('[data-href]') as HTMLElement | null;
    if (!a) return;
    if (this.mode === 'edit' && !(e.ctrlKey || e.metaKey)) return;
    const href = a.dataset['href'] ?? '';
    if (href.startsWith('#')) {
      e.preventDefault();
      this.goToBookmark(decodeURIComponent(href.slice(1)));
    } else if (/^(https?:|mailto:)/i.test(href)) window.open(href, '_blank', 'noopener,noreferrer');
  };

  /** Paragraph holding bookmark `name` (TOC entries and internal links point at bookmarks). O(document). */
  protected bookmarkParagraph(name: string): string | null {
    if (!this.doc) return null;
    const has = (list: Inline[]): boolean =>
      list.some((i) => (i.type === 'bookmarkStart' && i.name === name) || ((i.type === 'hyperlink' || i.type === 'wrap') && has(i.children)));
    for (const p of paragraphs(this.doc.body.blocks)) if (has(p.inlines)) return p.id;
    return null;
  }

  /** Scroll to a bookmark. Returns false when the document has no such bookmark. */
  goToBookmark(name: string): boolean {
    const id = this.bookmarkParagraph(name);
    if (!id || !this.engine || !this.view) return false;
    this.reveal(id, 0);
    return true;
  }

  private onKey = (e: KeyboardEvent): void => {
    const mod = e.ctrlKey || e.metaKey;
    if (!mod) return;
    const k = e.key.toLowerCase();
    if (this.options.hideToolbar && k !== 'p') return;
    if (k === 'f') {
      e.preventDefault();
      this.findInput.focus();
      this.findInput.select();
    } else if (k === 'p') {
      e.preventDefault();
      this.print();
    } else if (k === '=' || k === '+') {
      e.preventDefault();
      this.setZoom(this.getZoom() * 1.25);
    } else if (k === '-') {
      e.preventDefault();
      this.setZoom(this.getZoom() / 1.25);
    }
  };
}

function findLineFor(engine: LayoutEngine, para: string, offset: number): { page: number; x: number; y: number; h: number } | null {
  for (let i = Math.max(0, engine.pageIndexForFlat(engine.flatOf(para))); i < engine.pages.length; i++) {
    const p = engine.pages[i];
    for (const pl of p.lines) {
      if (pl.pl.para.id === para && offset >= pl.line.start && (offset < pl.line.end || pl.line.last)) return { page: i, x: pl.x, y: pl.y, h: pl.line.height };
    }
  }
  return null;
}
