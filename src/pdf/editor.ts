/** PdfEditor: implements OfficeEditor by wiring pdf.js loading, the viewer, search, sidebars and toolbar. */
import { Emitter } from '../core/emitter';
import { h, download } from '../core/dom';
import { MIME, type DocKind, type EditorEvents, type EditorMode, type EditorOptions, type OfficeEditor } from '../core/types';
import { stepZoom } from './geometry';
import { openPdf, PasswordCancelled, type PDFDocumentProxy, type PDFDocumentLoadingTask } from './pdfjs';
import { Viewer, type ZoomMode } from './viewer';
import { Search } from './search';
import { Thumbnails } from './thumbnails';
import { Outline } from './outline';
import { PdfToolbar } from './toolbar';
import { askPassword, showProperties } from './dialogs';
import { printDocument, type PrintJob, type PrintSource } from './print';
import { canvasStats } from './page-view';
import { EditSession } from './edit-session';
import { EditToolbar } from './edit-toolbar';
import type { Tool } from './annots/tools';

type Panel = 'thumbs' | 'outline' | 'comments' | null;

export class PdfEditor implements OfficeEditor {
  readonly kind: DocKind = 'pdf';
  private events = new Emitter<EditorEvents>();
  private t: (s: string) => string;
  private viewer: Viewer;
  private search: Search;
  private thumbs: Thumbnails;
  private outline: Outline;
  private toolbar: PdfToolbar;
  private sidebar: HTMLDivElement;
  private status: HTMLDivElement;
  private statusPage: HTMLSpanElement;
  private statusZoom: HTMLSpanElement;
  private loading: HTMLDivElement;
  private root: HTMLDivElement;
  private doc: PDFDocumentProxy | null = null;
  private task: PDFDocumentLoadingTask | null = null;
  private panel: Panel = null;
  private fileSize = 0;
  private mode: EditorMode;
  private printJob: PrintJob | null = null;
  private destroyed = false;
  readonly session: EditSession;
  private editBar: EditToolbar;

  constructor(private host: HTMLElement, private options: EditorOptions) {
    this.t = options.t ?? ((s) => s);
    this.mode = options.mode ?? 'edit';
    const t = this.t;
    host.classList.add('snx-pdf');
    this.toolbar = new PdfToolbar(t, {
      toggleThumbs: () => this.setPanel(this.panel === 'thumbs' ? null : 'thumbs'),
      toggleOutline: () => this.setPanel(this.panel === 'outline' ? null : 'outline'),
      prevPage: () => this.viewer.prev(),
      nextPage: () => this.viewer.next(),
      goToPage: (n) => this.viewer.goToPage(n - 1),
      zoomIn: () => this.setZoom(stepZoom(this.viewer.zoom, 1)),
      zoomOut: () => this.setZoom(stepZoom(this.viewer.zoom, -1)),
      setZoom: (v) => this.applyZoomValue(v),
      rotate: (d) => this.viewer.setRotation(this.viewer.rotation + d * 90),
      toggleSpread: () => {
        this.viewer.setSpread(this.viewer.spread === 'none' ? 'odd' : 'none');
        this.toolbar.tb.setActive('spread', this.viewer.spread !== 'none');
      },
      setTool: (tool) => this.setTool(tool),
      search: (q, o) => void this.search.find(q, o),
      searchPrev: () => this.search.prev(),
      searchNext: () => this.search.next(),
      print: () => this.print(),
      download: () => void this.downloadSafe(),
      properties: () => void this.properties(),
    });
    this.sidebar = h('div', { class: 'snx-pdf-sidebar', 'data-testid': 'pdf-sidebar', hidden: true });
    const body = h('div', { class: 'snx-pdf-body' }, this.sidebar);
    this.viewer = new Viewer(body, { t, onExternalLink: (u) => this.openExternal(u) });
    this.search = new Search(this.viewer);
    this.thumbs = new Thumbnails(this.viewer, t, { onMove: (from, to) => this.session.movePages(from, to) });
    this.outline = new Outline(this.viewer, t, (u) => this.openExternal(u));
    this.session = new EditSession(this.viewer, new Uint8Array(0), host, {
      t,
      author: () => this.options.author ?? '',
      fileName: () => this.options.fileName ?? 'document.pdf',
      onChange: (dirty) => {
        this.editBar.setHistory(this.session.undo.canUndo(), this.session.undo.canRedo());
        this.events.emit('change', { dirty });
      },
      onPagesChanged: (from) => {
        this.search.remap(from);
        this.syncPage(this.viewer.current);
      },
      selectedPages: () => (this.panel === 'thumbs' ? this.thumbs.selectedIndices() : []),
      error: (message, cause) => this.reportError(message, cause),
      onTool: (tool) => this.syncTool(tool),
      onSaved: (r) => this.onSaved(r),
    });
    this.sidebar.append(this.thumbs.el, this.outline.el, this.session.panel.el);
    const ses = this.session;
    this.editBar = new EditToolbar(t, {
      setTool: (tool) => this.setTool(tool),
      setStamp: (label) => {
        ses.tools.stamp = label;
        if (ses.tools.tool !== 'stamp') this.setTool('stamp');
      },
      setColor: (c) => ses.tools.setColor(c),
      setWidth: (w) => ses.tools.setWidth(w),
      deleteSelected: () => ses.tools.deleteSelected(),
      undo: () => this.undo(),
      redo: () => this.redo(),
      toggleComments: () => this.setPanel(this.panel === 'comments' ? null : 'comments'),
      toggleFieldHighlight: () => {
        const on = !this.root.classList.contains('snx-pdf-hl-fields');
        this.root.classList.toggle('snx-pdf-hl-fields', on);
        this.editBar.tb.setActive('fields', on);
      },
      rotatePages: (d) => ses.rotatePages(d),
      insertBlank: () => void ses.insertBlank(),
      deletePages: () => ses.deletePages(),
      extractPages: () => void ses.extractPages(),
      mergePdf: () => ses.mergePdf(),
      exportFlat: () => void this.downloadFlat(),
    });
    this.editBar.setHistory(false, false);
    this.editBar.setHasSelection(false);
    const syncSel = () => {
      const id = ses.layer.selected;
      this.editBar.setHasSelection(!!id);
      const a = id ? ses.store.get(id) : undefined;
      if (a) {
        this.editBar.setColor(a.color);
        if (a.width) this.editBar.setWidth(a.width);
      }
    };
    ses.layer.events.on('select', syncSel);
    ses.store.events.on('change', syncSel);
    this.statusPage = h('span', { 'data-testid': 'pdf-status-page' });
    this.statusZoom = h('span', { 'data-testid': 'pdf-status-zoom' });
    this.status = h('div', { class: 'snx-statusbar' }, this.statusPage, h('span', { class: 'spacer' }), this.statusZoom);
    this.loading = h('div', { class: 'snx-pdf-loading', 'data-testid': 'pdf-loading' }, t('Loading document…'));
    // Own positioned root: works whatever display the host element ends up with.
    this.root = h('div', { class: 'snx-pdf-root' });
    if (!options.hideToolbar) this.root.append(this.toolbar.tb.el, this.editBar.tb.el);
    this.root.append(body, this.status, this.loading);
    host.append(this.root);

    this.viewer.events.on('pagechange', ({ page }) => this.syncPage(page));
    this.viewer.events.on('zoomchange', ({ zoom, mode }) => {
      this.toolbar.setZoom(zoom, mode);
      this.statusZoom.textContent = Math.round(zoom * 100) + '%';
    });
    this.search.events.on('update', (s) => {
      let txt = '';
      if (s.query) {
        if (!s.total) txt = s.done ? t('No matches') : t('Searching…');
        else txt = `${s.current} ${t('of')} ${s.total}${s.done ? '' : '+'}`;
      }
      this.toolbar.setSearchCount(txt);
      this.toolbar.searchInput.classList.toggle('snx-pdf-notfound', !!s.query && s.done && !s.total);
    });
    host.addEventListener('keydown', this.onKey);
    this.setMode(this.mode);
  }

  async load(data: ArrayBuffer | Uint8Array): Promise<void> {
    const u8 = data instanceof Uint8Array ? data : new Uint8Array(data);
    this.fileSize = u8.byteLength;
    try {
      const { doc, task, password } = await openPdf(u8, { askPassword: (retry) => askPassword(this.root, this.t, retry) });
      if (this.destroyed) {
        void task.destroy();
        return;
      }
      this.doc = doc;
      this.task = task;
      this.session.setOriginal(u8, password);
      this.search.reset(doc.numPages);
      await this.viewer.setDocument(doc);
      this.syncPage(0);
      this.thumbs.build();
      this.session.setDocumentLoaded();
      this.loading.remove();
      this.search.startBackgroundIndex();
      this.events.emit('ready', { kind: 'pdf' });
    } catch (cause) {
      this.loading.remove();
      const message = cause instanceof PasswordCancelled ? this.t('A password is required to open this document.') : cause instanceof Error ? cause.message : String(cause);
      this.events.emit('error', { message, cause });
      throw cause instanceof PasswordCancelled ? new Error(message) : cause;
    }
  }

  private syncPage(page: number): void {
    const n = this.viewer.pageCount;
    this.toolbar.setPage(page, n);
    this.statusPage.textContent = `${this.t('Page')} ${page + 1} ${this.t('of')} ${n}`;
  }

  private setPanel(p: Panel): void {
    this.panel = p;
    this.sidebar.hidden = !p;
    this.thumbs.el.hidden = p !== 'thumbs';
    this.outline.el.hidden = p !== 'outline';
    this.toolbar.tb.setActive('thumbs', p === 'thumbs');
    this.toolbar.tb.setActive('outline', p === 'outline');
    this.editBar.tb.setActive('comments', p === 'comments');
    this.thumbs.setShown(p === 'thumbs');
    this.session.panel.setShown(p === 'comments');
    this.sidebar.classList.toggle('wide', p === 'comments');
    if (p === 'outline') void this.outline.load();
  }

  private setTool(tool: Tool): void {
    // Clicking the active annotation tool again returns to text selection.
    if (tool === this.session.tools.tool && tool !== 'select' && tool !== 'hand') tool = 'select';
    if (this.mode === 'view' && tool !== 'select' && tool !== 'hand') return;
    this.viewer.setHandTool(tool === 'hand');
    this.session.setTool(tool);
  }

  /** Reflect the active tool in both toolbars. */
  private syncTool(tool: Tool): void {
    if (tool !== 'hand') this.viewer.setHandTool(false);
    this.toolbar.setTool(tool === 'hand' ? 'hand' : 'select');
    if (tool !== 'select' && tool !== 'hand') this.toolbar.tb.setActive('select', false);
    this.editBar.setTool(tool);
    if (tool !== 'select' && tool !== 'hand') {
      const st = this.session.tools.styleFor(tool);
      this.editBar.setColor(st.color);
      this.editBar.setWidth(st.width);
    }
  }

  private applyZoomValue(v: string): void {
    if (v === 'auto' || v === 'page-width' || v === 'page-fit') this.viewer.setZoom(this.viewer.zoom, v as ZoomMode);
    else if (v !== 'custom') this.setZoom(Number(v));
  }

  private openExternal(url: string): void {
    if (/^(https?:|mailto:)/i.test(url)) window.open(url, '_blank', 'noopener,noreferrer');
  }

  private onKey = (e: KeyboardEvent): void => {
    if (!this.doc) return;
    const mod = e.ctrlKey || e.metaKey;
    const target = e.target as HTMLElement;
    const inField = target.closest('input, textarea, select, [contenteditable="true"]') != null;
    if (mod && e.key.toLowerCase() === 'f') {
      e.preventDefault();
      this.toolbar.searchInput.focus();
      this.toolbar.searchInput.select();
      return;
    }
    if (mod && e.key.toLowerCase() === 'p') {
      e.preventDefault();
      this.print();
      return;
    }
    if (mod && (e.key === '+' || e.key === '=')) {
      e.preventDefault();
      this.setZoom(stepZoom(this.viewer.zoom, 1));
      return;
    }
    if (mod && e.key === '-') {
      e.preventDefault();
      this.setZoom(stepZoom(this.viewer.zoom, -1));
      return;
    }
    if (mod && e.key === '0') {
      e.preventDefault();
      this.viewer.setZoom(1, 'auto');
      return;
    }
    if (e.key === 'Escape' && target === this.toolbar.searchInput) {
      this.toolbar.searchInput.value = '';
      this.search.clear();
      this.viewer.scrollEl.focus();
      return;
    }
    if (mod && !inField && e.key.toLowerCase() === 'z') {
      e.preventDefault();
      if (e.shiftKey) this.redo();
      else this.undo();
      return;
    }
    if (mod && !inField && e.key.toLowerCase() === 'y') {
      e.preventDefault();
      this.redo();
      return;
    }
    if (inField || mod || e.altKey) return;
    if (this.mode === 'edit' && this.session.tools.handleKey(e)) {
      e.preventDefault();
      return;
    }
    let handled = true;
    switch (e.key) {
      case 'PageDown':
      case 'n':
      case 'j':
        this.viewer.next();
        break;
      case 'PageUp':
      case 'p':
      case 'k':
        this.viewer.prev();
        break;
      case 'Home':
        this.viewer.goToPage(0);
        break;
      case 'End':
        this.viewer.goToPage(this.viewer.pageCount - 1);
        break;
      case '+':
      case '=':
        this.setZoom(stepZoom(this.viewer.zoom, 1));
        break;
      case '-':
        this.setZoom(stepZoom(this.viewer.zoom, -1));
        break;
      case 'r':
        this.viewer.setRotation(this.viewer.rotation + 90);
        break;
      case 'R':
        this.viewer.setRotation(this.viewer.rotation - 90);
        break;
      case 'h':
        this.setTool('hand');
        break;
      case 's':
        this.setTool('select');
        break;
      default:
        handled = false;
    }
    if (handled) e.preventDefault();
  };

  /** Toolbar download: failures are reported on screen and as an error event, never swallowed. */
  private async downloadSafe(): Promise<void> {
    try {
      const bytes = await this.save();
      download(bytes, this.options.fileName ?? 'document.pdf', MIME.pdf);
    } catch {
      /* save() already reported it */
    }
  }

  private reportError(message: string, cause?: unknown): void {
    this.showNotice(message, 'error', cause instanceof Error && cause.message !== message ? cause.message : undefined);
    this.events.emit('error', { message, cause });
  }

  private onSaved(r: { warnings: string[]; signed: boolean; mode: 'incremental' | 'full' }): void {
    if (r.signed)
      this.showNotice(
        this.t('This document is digitally signed. Your changes were appended as an update, so the existing signatures stay intact; they cover the signed version only.'),
        'info'
      );
    if (r.warnings.length) this.showNotice(this.t('The document was saved, but some changes could not be saved exactly:'), 'warning', r.warnings.join('\n'));
  }

  private noticeTimer = 0;
  /** A dismissable message above the pages (errors, save warnings). */
  private showNotice(message: string, kind: 'info' | 'warning' | 'error', detail?: string): void {
    this.root.querySelector('.snx-pdf-notice')?.remove();
    const close = h('button', { type: 'button', class: 'snx-pdf-notice-close', 'data-testid': 'pdf-notice-close', 'aria-label': this.t('Close') }, '×');
    const el = h(
      'div',
      { class: 'snx-pdf-notice ' + kind, 'data-testid': 'pdf-notice', role: kind === 'error' ? 'alert' : 'status' },
      h('div', { class: 'snx-pdf-notice-text' }, message, detail ? h('div', { class: 'snx-pdf-notice-detail' }, detail) : ''),
      close
    );
    close.addEventListener('click', () => el.remove());
    this.root.append(el);
    clearTimeout(this.noticeTimer);
    if (kind !== 'error') this.noticeTimer = window.setTimeout(() => el.remove(), 15000);
  }

  private async properties(): Promise<void> {
    if (this.doc) await showProperties(this.root, this.doc, this.t, this.options.fileName ?? 'document.pdf', this.fileSize);
  }

  // ---------- OfficeEditor ----------

  async save(): Promise<Uint8Array> {
    if (!this.doc) throw new Error('No document loaded');
    this.session.tools.closeEditor();
    let bytes: Uint8Array;
    try {
      // Nothing changed: hand back the original bytes untouched (exact round trip, no pdf-lib cost).
      bytes = this.session.isPristine() ? await this.doc.getData() : await this.session.build(false);
    } catch (cause) {
      this.reportError(this.t('Saving failed. Your changes are still here; please try again.'), cause);
      throw cause;
    }
    this.session.markSaved();
    this.events.emit('save', { bytes, mime: MIME.pdf, fileName: this.options.fileName ?? 'document.pdf' });
    return bytes;
  }

  /** 'pdf' = save(); 'pdf-flat' = annotations and form fields burned into the page content. */
  async export(format: string): Promise<Uint8Array> {
    if (!this.doc) throw new Error('No document loaded');
    if (format === 'pdf') return this.save();
    if (format === 'pdf-flat') {
      this.session.tools.closeEditor();
      return this.session.build(true);
    }
    throw new Error('Unsupported export format: ' + format);
  }

  private async downloadFlat(): Promise<void> {
    try {
      const bytes = await this.export('pdf-flat');
      download(bytes, (this.options.fileName ?? 'document.pdf').replace(/\.pdf$/i, '') + '-flattened.pdf', MIME.pdf);
    } catch (cause) {
      this.reportError(this.t('Export failed.'), cause);
    }
  }

  setMode(mode: EditorMode): void {
    this.mode = mode;
    this.host.dataset['mode'] = mode;
    this.session.setMode(mode);
    this.thumbs.setEditable(mode === 'edit');
    if (mode === 'view') {
      this.editBar.setTool('select');
      this.toolbar.setTool(this.viewer.scrollEl.classList.contains('snx-pdf-hand') ? 'hand' : 'select');
    }
  }

  getMode(): EditorMode {
    return this.mode;
  }

  isDirty(): boolean {
    return this.session.isDirty();
  }

  undo(): void {
    this.session.doUndo();
  }
  redo(): void {
    this.session.doRedo();
  }

  print(): void {
    if (!this.doc || this.printJob) return;
    if (this.session.isPristine()) {
      this.startPrint(this.viewer);
      return;
    }
    // Unsaved edits: print exactly what would be saved (annotations, filled fields, page operations).
    this.printJob = { cancel: () => undefined, done: Promise.resolve(false) };
    void (async () => {
      let tmp: Awaited<ReturnType<typeof openPdf>> | null = null;
      try {
        const bytes = await this.session.build(false, undefined, false);
        const pw = this.session.openPassword;
        tmp = await openPdf(bytes, { askPassword: async (retry) => (retry ? null : (pw ?? null)) });
        const d = tmp.doc;
        this.printJob = null;
        this.startPrint({ pageCount: d.numPages, getPage: (i) => d.getPage(i + 1) }, () => void tmp?.task.destroy());
      } catch (cause) {
        this.printJob = null;
        void tmp?.task.destroy();
        this.reportError(this.t('Printing failed.'), cause);
      }
    })();
  }

  private startPrint(src: PrintSource, after?: () => void): void {
    const job = printDocument(src, this.root, this.t);
    this.printJob = job;
    void job.done
      .catch((cause) => this.events.emit('error', { message: this.t('Printing failed.'), cause }))
      .finally(() => {
        this.printJob = null;
        after?.();
      });
  }

  setZoom(zoom: number): void {
    this.viewer.setZoom(zoom, 'custom');
  }

  getZoom(): number {
    return this.viewer.zoom;
  }

  find(query: string, opts?: { caseSensitive?: boolean; wholeWord?: boolean }): number {
    if (this.toolbar.searchInput.value !== query) this.toolbar.searchInput.value = query;
    return this.search.find(query, opts);
  }

  /** Diagnostics for perf tests. */
  stats(): { liveCanvases: number; peakCanvases: number; liveViews: number; currentPage: number; pageCount: number } {
    return { liveCanvases: canvasStats.live, peakCanvases: canvasStats.peak, ...this.viewer.stats(), currentPage: this.viewer.current + 1, pageCount: this.viewer.pageCount };
  }

  goToPage(n: number): void {
    this.viewer.goToPage(n - 1);
  }

  destroy(): void {
    if (this.destroyed) return;
    this.destroyed = true;
    this.printJob?.cancel();
    clearTimeout(this.noticeTimer);
    this.host.removeEventListener('keydown', this.onKey);
    this.session.destroy();
    this.search.destroy();
    this.thumbs.destroy();
    this.viewer.destroy();
    void this.task?.destroy();
    this.doc = null;
    this.events.clear();
    this.host.classList.remove('snx-pdf');
    this.host.replaceChildren();
  }

  on<K extends keyof EditorEvents>(type: K, fn: (e: EditorEvents[K]) => void): () => void {
    return this.events.on(type, fn);
  }
}
