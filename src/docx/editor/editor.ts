/**
 * DocxEditor: the word-processor editing layer on top of DocxViewer.
 *
 * State: a selection (anchor/focus model positions), a goal x for vertical moves and "pending" run formatting at a
 * collapsed caret. Every edit goes through `apply(result)`: the model command has already mutated the document;
 * here it is pushed on the undo stack, laid out incrementally (visible pages synchronously) and the caret is moved.
 * Input (keyboard, IME, clipboard), mouse, toolbar, tables and find/replace live in their own controllers.
 */
import type { EditorOptions, EditorMode } from '../../core/types';
import type { Change, DocxDocument, EditResult, Paragraph, Pos, RunProps } from '../model';
import { applyOps, getParagraph, makeUndoCommand, paragraphLength, paragraphText, paragraphs, type Patch } from '../model';
import { caretRect, findLine, hitTest, partOf } from '../layout';
import { DocxViewer, type DocxViewerOptions } from '../render/viewer';
import { findQuote } from '../render/find';
import { trackedReplace } from './revisions';
import { clampPos, drawnPos, filePos, isCollapsed, selParagraphs, selRange, type Sel } from './commands';
import { caretX, docEnd, docStart, edgeParagraph, lineEdge, moveChar, moveVertical, moveWord, wordAt } from './nav';
import { CaretView, pageSelection, selInfo, type SelInfo } from './overlay';
import { InputController } from './input';
import { MouseController } from './mouse';
import { FormatBar } from './format-bar';
import { FindReplacePanel } from './find-replace';
import { TableUi } from './table-ui';
import { ReviewController } from './review';
import { DocTools } from './doc-tools';
import { NavPane } from './nav-pane';
import { Ruler } from './ruler';
import css from './editor.css?inline';

export function injectEditorCss(d: Document): void {
  if (d.head.querySelector('style[data-snx-office="docx-editor"]')) return;
  const s = d.createElement('style');
  s.dataset['snxOffice'] = 'docx-editor';
  s.textContent = css;
  d.head.append(s);
}

export type Motion =
  | 'left' | 'right' | 'wordLeft' | 'wordRight' | 'lineStart' | 'lineEnd' | 'up' | 'down'
  | 'pageUp' | 'pageDown' | 'docStart' | 'docEnd';

export interface ApplyOpts {
  /** Undo merge key (typing merges into words). */
  merge?: string;
  label?: string;
  /** Caret after the edit (default: the result's caret). */
  caret?: Pos;
  /** Selection after the edit (overrides caret). */
  select?: Sel;
  /** Keep pending caret formatting. */
  keepPending?: boolean;
}

export class DocxEditor extends DocxViewer {
  sel: Sel | null = null;
  /** Page of the caret (needed for header/footer positions, which repeat on many pages). */
  selPage = 0;
  /** Run formatting toggled at a collapsed caret, applied to the next typed text. */
  pending: Patch<RunProps> | null = null;
  /** Format painter: run props captured from the selection. */
  painter: RunProps | null = null;
  readonly caret: CaretView;
  readonly input: InputController;
  readonly mouse: MouseController;
  readonly formatBar: FormatBar;
  readonly findPanel: FindReplacePanel;
  readonly tables: TableUi;
  readonly review: ReviewController;
  readonly tools: DocTools;
  readonly navPane: NavPane;
  readonly ruler: Ruler;
  /** Timings of the last edit (ms): model command + layout + caret. */
  lastEditMs = 0;
  private goalX: number | null = null;
  private info: SelInfo | null = null;
  /** Start of the ordered selection as filePos counts it, captured when the selection is set (the model may change before apply()). */
  private selFrom: Pos | null = null;
  private undoAcc: { changes: Change[]; caret?: Pos } | null = null;
  private uiRaf = 0;
  private focused = false;

  constructor(host: HTMLElement, options: DocxViewerOptions & EditorOptions = {}) {
    super(host, options);
    injectEditorCss(host.ownerDocument);
    this.app.classList.add('snx-docx-editor');
    this.caret = new CaretView(host.ownerDocument);
    this.input = new InputController(this);
    this.mouse = new MouseController(this);
    this.tables = new TableUi(this);
    this.formatBar = new FormatBar(this);
    this.findPanel = new FindReplacePanel(this);
    this.review = new ReviewController(this);
    this.tools = new DocTools(this);
    this.navPane = new NavPane(this);
    this.ruler = new Ruler(this);
    if (options.hideToolbar) this.ruler.toggle(false);
    this.input.ta.addEventListener('focus', () => this.setFocused(true));
    this.input.ta.addEventListener('blur', () => this.setFocused(false));
  }

  tr(s: string): string {
    return this.t(s);
  }

  isEditable(): boolean {
    return this.mode === 'edit' && !!this.doc;
  }

  // ------------------------------------------------------------------ lifecycle

  override setDocument(doc: DocxDocument): void {
    doc.trackAs = this.options.track ? this.options.author || 'Author' : undefined;
    super.setDocument(doc);
    const view = this.view!;
    const engine = this.engine!;
    view.layer.append(this.caret.el, this.input.ta);
    view.addOverlay((p) => pageSelection(engine, this.info, p));
    const onLayout = engine.onUpdate;
    engine.onUpdate = (u) => {
      onLayout?.(u);
      // Pages at/after the caret page were rebuilt: its page box may have moved.
      if (this.sel && u.from <= this.selPage) this.paintCaret(false);
    };
    this.mouse.attach(view.scroll);
    this.pending = null;
    this.painter = null;
    const first = edgeParagraph(doc.body.blocks, 1);
    this.sel = null;
    if (first) this.setSelection({ para: first.id, offset: 0 });
    this.formatBar.onDocument();
    this.review.attach();
    view.addViewListener(() => this.ruler.schedule());
    if (this.navPane.isOpen()) this.navPane.refresh();
    this.tools.update();
  }

  override setMode(mode: EditorMode): void {
    super.setMode(mode);
    this.paintCaret(false);
    this.scheduleUi();
  }

  override destroy(): void {
    if (this.uiRaf) cancelAnimationFrame(this.uiRaf);
    this.mouse.detach();
    this.ruler.destroy();
    this.findPanel.close();
    this.tables.closeMenu();
    super.destroy();
  }

  override undo(): void {
    this.history('undo');
  }

  override redo(): void {
    this.history('redo');
  }

  /** Move the caret to a bookmark (internal links, TOC entries). */
  override goToBookmark(name: string): boolean {
    const id = this.bookmarkParagraph(name);
    if (!id) return false;
    const pos = { para: id, offset: 0 };
    this.setSelection(pos, pos, { scroll: true });
    return true;
  }

  focus(): void {
    this.input.ta.focus({ preventScroll: true });
  }

  // ------------------------------------------------------------------ selection & caret

  setSelection(anchor: Pos, focus: Pos = anchor, opts: { keepGoal?: boolean; scroll?: boolean; keepPending?: boolean; page?: number } = {}): void {
    const doc = this.doc;
    if (!doc) return;
    const prev = this.sel;
    this.sel = { anchor, focus };
    if (!opts.keepGoal) this.goalX = null;
    if (!opts.keepPending) this.pending = null;
    if (opts.page != null) this.selPage = opts.page;
    const hadRange = !!this.info;
    this.info = selInfo(doc, this.sel);
    this.selFrom = filePos(doc, this.info ? this.info.from : focus);
    if (hadRange || this.info) this.view?.refreshOverlays();
    this.paintCaret(!!opts.scroll);
    this.scheduleUi();
    if (!prev || prev.anchor !== anchor || prev.focus !== focus) this.emitter.emit('selectionchange', { para: focus.para, offset: focus.offset, collapsed: isCollapsed(this.sel) });
  }

  /** Ordered selection range. */
  range(): [Pos, Pos] | null {
    const doc = this.doc;
    const sel = this.sel;
    if (!sel || !doc) return null;
    // Positions may be stale for a moment while an edit is being applied (e.g. their paragraph was merged away).
    if (!doc.index.blocks.has(sel.anchor.para) || !doc.index.blocks.has(sel.focus.para)) return null;
    return selRange(doc, sel);
  }

  selectAll(): void {
    if (!this.doc || !this.sel) return;
    this.setSelection(docStart(this.doc, this.sel.focus.para), docEnd(this.doc, this.sel.focus.para));
  }

  /** Make sure the page showing `pos` is laid out (body positions far below the laid-out pages). */
  private ensureLaidOut(pos: Pos): void {
    const engine = this.engine;
    if (!engine || partOf(engine.doc, pos.para) !== 'body') return;
    const f = engine.flatOf(pos.para);
    if (f >= 0) engine.ensureFlat(f);
  }

  /** Position the caret element and the input proxy; optionally scroll the caret into view. */
  paintCaret(scroll: boolean): void {
    const engine = this.engine;
    const view = this.view;
    const sel = this.sel;
    if (!engine || !view || !sel) return this.caret.hide();
    let r = caretRect(engine, sel.focus, this.selPage);
    if (!r) {
      this.ensureLaidOut(sel.focus);
      r = caretRect(engine, sel.focus, this.selPage);
    }
    const el = r ? view.pageElement(r.page) : null;
    if (!r || !el) return this.caret.hide();
    this.selPage = r.page;
    const left = parseFloat(el.style.left) || 0;
    const top = parseFloat(el.style.top) || 0;
    if (isCollapsed(sel) && this.mode === 'edit') this.caret.place(left + r.x, top + r.y, r.h, null);
    else this.caret.hide();
    this.input.moveTo(left + r.x, top + r.y, r.h);
    if (scroll) view.scrollIntoView(r.page, r.x, r.y, r.h, 24);
  }

  private setFocused(on: boolean): void {
    this.focused = on;
    this.app.classList.toggle('snx-docx-focused', on);
  }

  hasFocus(): boolean {
    return this.focused;
  }

  /** Keyboard caret motion; `extend` keeps the anchor (Shift). */
  move(m: Motion, extend: boolean): void {
    const doc = this.doc;
    const engine = this.engine;
    const sel = this.sel;
    if (!doc || !engine || !sel) return;
    const f = sel.focus;
    // Collapsing a range with Left/Right goes to its edge.
    if (!extend && !isCollapsed(sel) && (m === 'left' || m === 'right')) {
      const [a, b] = selRange(doc, sel);
      const p = m === 'left' ? a : b;
      return this.setSelection(p, p, { scroll: true });
    }
    let next: Pos = f;
    let keepGoal = false;
    let page = this.selPage;
    switch (m) {
      case 'left':
        next = moveChar(doc, f, -1);
        break;
      case 'right':
        next = moveChar(doc, f, 1);
        break;
      case 'wordLeft':
        next = moveWord(doc, f, -1);
        break;
      case 'wordRight':
        next = moveWord(doc, f, 1);
        break;
      case 'lineStart':
        next = lineEdge(engine, f, 'start', page);
        break;
      case 'lineEnd':
        next = lineEdge(engine, f, 'end', page);
        break;
      case 'docStart':
        next = docStart(doc, f.para);
        break;
      case 'docEnd':
        next = docEnd(doc, f.para);
        break;
      case 'up':
      case 'down': {
        if (this.goalX == null) this.goalX = caretX(engine, f, page);
        const v = this.goalX == null ? null : moveVertical(engine, f, this.goalX, m === 'up' ? -1 : 1, page);
        if (v) {
          next = v.pos;
          page = v.page;
        } else next = m === 'up' ? lineEdge(engine, f, 'start', page) : lineEdge(engine, f, 'end', page);
        keepGoal = !!v;
        break;
      }
      case 'pageUp':
      case 'pageDown': {
        const v = this.pageMove(m === 'pageUp' ? -1 : 1);
        if (v) {
          next = v.pos;
          page = v.page;
        }
        keepGoal = true;
        break;
      }
    }
    this.setSelection(extend ? sel.anchor : next, next, { keepGoal, scroll: true, page });
  }

  private pageMove(dir: 1 | -1): { pos: Pos; page: number } | null {
    const view = this.view;
    const engine = this.engine;
    const sel = this.sel;
    if (!view || !engine || !sel) return null;
    const r = caretRect(engine, sel.focus, this.selPage);
    if (!r) return null;
    if (this.goalX == null) this.goalX = r.x;
    const z = view.getZoom();
    const dy = (view.scroll.clientHeight / z) * 0.9 * dir;
    const el = view.pageElement(r.page);
    const layerY = (parseFloat(el?.style.top ?? '0') || 0) + r.y + dy;
    if (dir === 1) engine.ensure(r.page + 3);
    const pg = Math.min(engine.pages.length - 1, view.pageAtY(Math.max(0, layerY)));
    const pel = view.pageElement(pg);
    const y = layerY - (parseFloat(pel?.style.top ?? '0') || 0);
    view.scroll.scrollTop += dy * z;
    const hit = this.hitPage(pg, this.goalX, y, 'body');
    return hit ? { pos: hit, page: pg } : null;
  }

  /** Model position at page coordinates, restricted to the body or a header/footer part. */
  hitPage(page: number, x: number, y: number, part: string): Pos | null {
    const engine = this.engine;
    const p = engine?.pages[page];
    if (!engine || !p) return null;
    if (part === 'body') y = Math.max(p.top + 0.5, Math.min(p.bottom - 0.5, y));
    // hitTest decides the part from y; clamping keeps body hits in the body.
    return hitTestPart(this, page, x, y, part);
  }

  /** Word at the caret (double click) and paragraph (triple click). */
  wordRange(pos: Pos): [Pos, Pos] {
    const text = paragraphText(getParagraph(this.doc!, pos.para));
    const [a, b] = wordAt(text, pos.offset);
    return [{ para: pos.para, offset: a }, { para: pos.para, offset: b }];
  }

  paragraphRange(pos: Pos): [Pos, Pos] {
    const p = getParagraph(this.doc!, pos.para);
    return [{ para: p.id, offset: 0 }, { para: p.id, offset: paragraphLength(p) }];
  }

  // ------------------------------------------------------------------ edits

  /**
   * Record an applied edit: undo entry, dirty flag, incremental layout, caret. Returns false when nothing changed.
   * Refuses (and returns false) in view mode — callers check isEditable() before mutating.
   */
  apply(r: EditResult | null, opts: ApplyOpts = {}): boolean {
    const doc = this.doc;
    if (!doc || !r) return false;
    const t0 = performance.now();
    if (doc.trackAs && (r.met || (r.inverse.length && !r.tracked))) {
      this.relayout([...r.changes, ...applyOps(doc, r.inverse).changes]);
      this.refuse(r.met);
      return false;
    }
    if (!r.inverse.length) {
      const c = opts.caret ?? r.caret;
      if (opts.select) this.setSelection(opts.select.anchor, opts.select.focus, { scroll: true });
      else if (c) this.setSelection(c, c, { scroll: true, keepPending: opts.keepPending });
      return false;
    }
    // The command already ran: the old selection may reference merged-away paragraphs, so use the start captured
    // when that selection was set rather than re-ordering it now.
    const before = this.selFrom ?? undefined;
    const cmd = makeUndoCommand(doc, { ...r, caret: r.caret && filePos(doc, r.caret) }, (changes, caret) => this.onHistory(changes, caret), {
      label: opts.label,
      mergeKey: opts.merge,
      caretBefore: before,
    });
    this.undoManager.push(cmd);
    this.afterChange(r.changes, opts.caret ?? r.caret, opts);
    this.lastEditMs = performance.now() - t0;
    return true;
  }

  /** Tell the host that an edit was not made: it met the change drawn for the mark `id`, or could not be tracked. */
  refuse(id?: string): void {
    this.emitter.emit('refused', { id });
  }

  /** Select a quote where it reads in the body (see findQuote) and scroll to it; when it is gone, its paragraph. */
  showQuote(quote: string, paragraph?: number): boolean {
    if (!this.doc) return false;
    const m = findQuote(this.doc, quote, paragraph);
    if (m) this.setSelection({ para: m.para, offset: m.from }, { para: m.para, offset: m.to }, { scroll: true });
    else if (paragraph) {
      const p = [...paragraphs(this.doc.body.blocks)].filter((x) => !x.drawn)[paragraph - 1];
      if (p) this.setSelection(...this.paragraphRange({ para: p.id, offset: 0 }), { scroll: true });
    }
    return !!m;
  }

  /** Write `text` at a quote as tracked changes by `author` (default: the author option), as one undo step. */
  suggest(change: { quote: string; text: string; mode?: 'replace' | 'insert_after'; paragraph?: number; author?: string }): 'replaced' | 'inserted' | 'not_found' | 'refused' {
    if (!this.isEditable() || !this.doc) return 'refused';
    const m = findQuote(this.doc, change.quote, change.paragraph);
    if (!m) return 'not_found';
    const after = change.mode === 'insert_after';
    const author = change.author ?? this.options.author ?? 'Author';
    const from = after ? m.to : m.from;
    const text = after ? ' ' + change.text : change.text;
    const r = trackedReplace(this.doc, m.para, from, m.to, text, author);
    this.apply(r, { label: 'Suggest' });
    if (!r.tracked) return 'refused';
    return after ? 'inserted' : 'replaced';
  }

  private afterChange(changes: Change[], caret: Pos | undefined, opts: ApplyOpts = {}): void {
    const doc = this.doc!;
    this.relayout(changes);
    this.emitter.emit('change', { dirty: this.isDirty() });
    if (opts.select) {
      this.setSelection(clampPos(doc, opts.select.anchor), clampPos(doc, opts.select.focus), { scroll: true });
      return;
    }
    const c = clampPos(doc, caret ?? this.sel?.focus ?? { para: '', offset: 0 });
    this.setSelection(c, c, { scroll: true, keepPending: opts.keepPending });
  }

  private onHistory(changes: Change[], caret: Pos | undefined): void {
    if (this.undoAcc) {
      this.undoAcc.changes.push(...changes);
      if (caret) this.undoAcc.caret = caret;
    } else this.afterChange(changes, caret);
  }

  private history(which: 'undo' | 'redo'): void {
    const { undoManager } = this;
    if (!this.isEditable() || !(which === 'undo' ? undoManager.canUndo() : undoManager.canRedo())) return;
    this.undoAcc = { changes: this.review.draw([]) };
    let ok = false;
    try {
      ok = undoManager[which]();
    } finally {
      const acc = this.undoAcc;
      this.undoAcc = null;
      acc.changes.push(...this.review.draw());
      if (ok) this.afterChange(acc.changes, acc.caret && drawnPos(this.doc!, acc.caret));
      else this.relayout(acc.changes);
    }
  }

  /** After style / numbering definition changes that ops do not describe. */
  relayoutAll(): void {
    const engine = this.engine;
    const view = this.view;
    if (!engine || !view) return;
    engine.invalidateAll();
    engine.ensure(view.visibleRange()[1] + 2);
    engine.schedule();
    this.paintCaret(false);
  }

  /** The paragraphs touched by the selection. */
  selectedParagraphs(): Paragraph[] {
    return this.doc && this.sel ? selParagraphs(this.doc, this.sel) : [];
  }

  // ------------------------------------------------------------------ toolbar state

  scheduleUi(): void {
    if (this.uiRaf || typeof requestAnimationFrame !== 'function') return;
    this.uiRaf = requestAnimationFrame(() => {
      this.uiRaf = 0;
      this.formatBar.update();
      this.ruler.update();
    });
  }

  /** Line of the caret (for tests and tools). */
  caretLine(): ReturnType<typeof findLine> {
    return this.engine && this.sel ? findLine(this.engine, this.sel.focus, this.selPage) : null;
  }
}

function hitTestPart(ed: DocxEditor, page: number, x: number, y: number, part: string): Pos | null {
  const h = hitTest(ed.engine!, page, x, y);
  if (!h) return null;
  const hp = h.part === 'body' ? 'body' : (h.partPath ?? 'body');
  if (hp !== part) {
    if (part !== 'body') return null;
    const p = ed.engine!.pages[page];
    const h2 = hitTest(ed.engine!, page, x, Math.max(p.top + 0.5, Math.min(p.bottom - 0.5, y)));
    return h2 && h2.part === 'body' ? h2.pos : null;
  }
  return h.pos;
}
