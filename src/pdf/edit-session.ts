/**
 * Everything that makes the PDF editable, kept out of the viewer: undo history and dirty tracking,
 * the annotation store/overlay/tools/panel, the form store/layer, the page list operations and their
 * extra sources (merged files, blank pages), and building the save input for the worker.
 */
import { download, h } from '../core/dom';
import { UndoManager } from '../core/undo';
import { MIME, type EditorMode } from '../core/types';
import { AnnotStore } from './annots/store';
import { AnnotLayer } from './annots/layer';
import { AnnotTools, type Tool } from './annots/tools';
import { AnnotPanel } from './annots/panel';
import { FormStore } from './forms/store';
import { FormLayer } from './forms/layer';
import { blankPdf, deletePages, insertPages, isIdentity, movePages, newKey, remapIndices, rotatePages, type PageEntry } from './pages';
import { openPdf } from './pdfjs';
import { askPassword } from './dialogs';
import { runSave } from './save/client';
import type { SaveInput } from './save/write';
import type { Viewer } from './viewer';

export interface SessionHooks {
  t(s: string): string;
  author(): string;
  fileName(): string;
  /** Dirty flag changed, or the undo history moved. */
  onChange(dirty: boolean): void;
  /** Page list changed: from[i] = previous index of page i. */
  onPagesChanged(from: number[]): void;
  /** Indices of pages selected in the thumbnail rail (may be empty). */
  selectedPages(): number[];
  error(message: string, cause?: unknown): void;
  /** A save finished: what the user should know about it (signatures, approximations). */
  onSaved?(report: { warnings: string[]; signed: boolean; mode: 'incremental' | 'full' }): void;
  /** The annotation tool changed (toolbar state). */
  onTool?(tool: Tool): void;
}

export class EditSession {
  readonly undo = new UndoManager();
  readonly store: AnnotStore;
  readonly layer: AnnotLayer;
  readonly tools: AnnotTools;
  readonly panel: AnnotPanel;
  readonly forms: FormStore;
  readonly formLayer: FormLayer;
  private depth = 0;
  private unreachable = false;
  private extra = new Map<number, { bytes: Uint8Array; password?: string }>();
  private password: string | undefined;
  private nextSrc = 1;
  private blankSrc = new Map<string, number>();
  private originalCount = 0;
  private mode: EditorMode = 'edit';

  constructor(private viewer: Viewer, private original: Uint8Array, private root: HTMLElement, private hooks: SessionHooks) {
    const dirty = (d: number) => this.bump(d);
    this.store = new AnnotStore(this.undo, dirty);
    this.layer = new AnnotLayer(viewer, this.store);
    this.tools = new AnnotTools(this.layer, { author: hooks.author, t: hooks.t, dialogHost: root, onTool: (tool) => hooks.onTool?.(tool) });
    this.panel = new AnnotPanel(this.layer, hooks.t);
    this.forms = new FormStore(this.undo, dirty);
    this.formLayer = new FormLayer(viewer, this.forms);
  }

  /** Password the document was opened with (saved files keep the original encryption). */
  get openPassword(): string | undefined {
    return this.password;
  }

  setOriginal(bytes: Uint8Array, password?: string): void {
    this.original = bytes;
    this.password = password;
  }

  setDocumentLoaded(): void {
    this.originalCount = this.viewer.pageCount;
  }

  private bump(d: number): void {
    if (d > 0 && this.depth < 0) this.unreachable = true;
    this.depth += d;
    this.hooks.onChange(this.isDirty());
  }

  isDirty(): boolean {
    return this.depth !== 0 || this.unreachable;
  }

  markSaved(): void {
    this.depth = 0;
    this.unreachable = false;
    this.hooks.onChange(false);
  }

  doUndo(): void {
    if (this.mode === 'view') return;
    this.tools.closeEditor();
    this.undo.undo();
  }

  doRedo(): void {
    if (this.mode === 'view') return;
    this.tools.closeEditor();
    this.undo.redo();
  }

  setMode(mode: EditorMode): void {
    this.mode = mode;
    const ro = mode === 'view';
    this.tools.setReadOnly(ro);
    this.store.setReadOnly(ro);
    this.forms.setReadOnly(ro);
    this.formLayer.setReadOnly(ro);
    this.panel.setReadOnly(ro);
  }

  setTool(tool: Tool): void {
    if (this.mode === 'view' && tool !== 'select' && tool !== 'hand') return;
    this.tools.setTool(tool);
  }

  // ---------- page operations ----------

  private targets(): number[] {
    const sel = this.hooks.selectedPages();
    return sel.length ? sel : [this.viewer.current];
  }

  /** Replace the page list as one undoable step. */
  applyPages(next: PageEntry[]): void {
    if (this.mode === 'view') return;
    const prev = this.viewer.entries.slice();
    const set = (list: PageEntry[]) => {
      const from = remapIndices(this.viewer.entries, list);
      this.tools.closeEditor();
      this.layer.select(null);
      this.viewer.setPages(list);
      this.hooks.onPagesChanged(from);
      // Rebuilt thumbnails may have taken the focused element away: keep shortcuts working.
      const act = document.activeElement;
      if (!act || act === document.body || !this.root.contains(act)) this.viewer.scrollEl.focus({ preventScroll: true });
    };
    set(next);
    this.undo.push({
      undo: () => {
        set(prev);
        this.bump(-1);
      },
      redo: () => {
        set(next);
        this.bump(1);
      },
    });
    this.bump(1);
  }

  rotatePages(dir: 1 | -1): void {
    this.applyPages(rotatePages(this.viewer.entries, this.targets(), dir * 90));
  }

  deletePages(): void {
    const which = this.targets();
    if (which.length >= this.viewer.pageCount) {
      this.hooks.error(this.hooks.t('A document must keep at least one page.'));
      return;
    }
    this.applyPages(deletePages(this.viewer.entries, which));
  }

  movePages(from: number[], to: number): void {
    const next = movePages(this.viewer.entries, from, to);
    if (next.every((e, i) => e === this.viewer.entries[i])) return;
    this.applyPages(next);
  }

  async insertBlank(): Promise<void> {
    if (this.mode === 'view') return;
    const cur = this.viewer.current;
    const s = this.viewer.sizes[cur] ?? { w: 612, h: 792, rotate: 0 };
    const [w, hgt] = s.rotate % 180 ? [s.h, s.w] : [s.w, s.h];
    const W = Math.round(w);
    const H = Math.round(hgt);
    const id = await this.blankSource(W, H);
    this.applyPages(insertPages(this.viewer.entries, cur + 1, [{ key: newKey(), src: id, index: 0, rotate: 0, blank: { w: W, h: H } }]));
    this.viewer.goToPage(cur + 1);
  }

  private async blankSource(w: number, hgt: number): Promise<number> {
    const k = `${w}x${hgt}`;
    let id = this.blankSrc.get(k);
    if (id == null) {
      const { doc } = await openPdf(blankPdf(w, hgt), { askPassword: async () => null });
      id = this.nextSrc++;
      this.viewer.sources.set(id, doc);
      this.blankSrc.set(k, id);
    }
    return id;
  }

  /** Ask for a PDF file and append its pages. */
  mergePdf(): void {
    if (this.mode === 'view') return;
    const input = h('input', { type: 'file', accept: 'application/pdf,.pdf', 'data-testid': 'pdf-merge-input', style: 'display:none' });
    input.addEventListener('change', () => {
      const f = input.files?.[0];
      input.remove();
      if (f) void f.arrayBuffer().then((b) => this.mergeBytes(new Uint8Array(b)));
    });
    this.root.append(input);
    input.click();
  }

  async mergeBytes(bytes: Uint8Array): Promise<void> {
    try {
      const { doc, password } = await openPdf(bytes, { askPassword: (retry) => askPassword(this.root, this.hooks.t, retry) });
      const id = this.nextSrc++;
      this.viewer.sources.set(id, doc);
      this.extra.set(id, { bytes, password });
      const pages: PageEntry[] = [];
      for (let i = 0; i < doc.numPages; i++) pages.push({ key: newKey(), src: id, index: i, rotate: 0 });
      const at = this.viewer.pageCount;
      this.applyPages(insertPages(this.viewer.entries, at, pages));
      this.viewer.goToPage(at);
    } catch (cause) {
      this.hooks.error(this.hooks.t('This file could not be merged.'), cause);
    }
  }

  // ---------- saving ----------

  /** The model as a plain, cloneable save request. `only` limits it to those page indices (extract). */
  saveInput(flatten = false, only?: number[]): SaveInput {
    const entries = only ? only.map((i) => this.viewer.entries[i]) : this.viewer.entries;
    const identity = !only && isIdentity(entries, this.originalCount);
    const keys = new Set(entries.map((e) => e.key));
    const srcs = new Set(entries.map((e) => e.src));
    return {
      original: this.original,
      password: this.password,
      sources: [...this.extra].filter(([id]) => srcs.has(id)).map(([id, s]) => ({ id, bytes: s.bytes, password: s.password })),
      pages: identity ? null : entries.map((e) => ({ ...e })),
      annots: this.store.authored().filter((a) => keys.has(a.page)),
      removed: [...this.store.hiddenSources()].filter(([, page]) => keys.has(page)).map(([sourceId, page]) => ({ sourceId, page })),
      fields: this.forms.changes(),
      flatten,
      // Extracted pages are a new file: never carry the rest of the original along.
      rewrite: !!only,
    };
  }

  /** True when saving would only reproduce the original file. */
  isPristine(): boolean {
    const i = this.saveInput();
    return !i.pages && !i.annots.length && !i.removed.length && !i.fields.length;
  }

  /** `report` = tell the user about signatures and approximations (not for print copies). */
  async build(flatten = false, only?: number[], report = true): Promise<Uint8Array> {
    const input = this.saveInput(flatten, only);
    if (!report) input.rewrite = true;
    const { bytes, warnings, signed, mode } = await runSave(input);
    if (warnings.length) console.warn('[snx-pdf] save warnings', warnings);
    if (report) this.hooks.onSaved?.({ warnings, signed: signed && mode === 'incremental', mode });
    return bytes;
  }

  async extractPages(): Promise<void> {
    const which = this.targets();
    try {
      const bytes = await this.build(false, which);
      const base = this.hooks.fileName().replace(/\.pdf$/i, '');
      download(bytes, `${base}-pages-${which.map((i) => i + 1).join('_').slice(0, 40)}.pdf`, MIME.pdf);
    } catch (cause) {
      this.hooks.error(this.hooks.t('Extracting pages failed.'), cause);
    }
  }

  destroy(): void {
    this.tools.destroy();
    this.layer.destroy();
    this.panel.destroy();
    this.formLayer.destroy();
    for (const [id, doc] of this.viewer.sources) if (id !== 0) void doc.loadingTask.destroy();
  }
}
