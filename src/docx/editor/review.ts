/**
 * Review UI: comment balloons in a margin right of the pages (with the commented text highlighted), a host's
 * marks over quoted passages, and accept / reject all tracked changes.
 *
 * Cost model: comment ranges are recomputed (O(document)) only after edits pause; balloons are built only for the
 * pages near the viewport, by scanning those pages' lines (O(lines on screen)), once per view update.
 */
import type { Change, DocComment, Pos } from '../model';
import { Tx, drawnRanges, emptyParagraph, getParagraph, locate, paragraphs, propsAt, withoutDrawn } from '../model';
import type { PageLayout } from '../layout';
import type { OverlayRect } from '../render/view';
import { drawnPos, filePos, isCollapsed } from './commands';
import type { DocxEditor } from './editor';
import { findQuote, type FindMatch } from '../render/find';
import { pageSelection, selInfo, type SelInfo } from './overlay';
import { commentRanges, countRevisions, resolveAllRevisions, trackedReplace, withoutExtra, type CommentRange } from './revisions';

const GUTTER = 280;

interface Anchor {
  c: DocComment;
  range: CommentRange;
  info: SelInfo | null;
}

/** A passage to highlight. With `change`, and where typing is tracked, the words that differ are drawn there as a tracked change. */
export interface Mark {
  /** Its own: a click, a refused edit and showMark name the mark by it. */
  id: string;
  quote: string;
  paragraph?: number;
  color: string;
  /** `numbered: false` leaves an added paragraph out of its neighbour's list, for a text that brings its own number. */
  change?: { text: string; mode?: 'replace' | 'insert_after'; numbered?: false };
}

export class ReviewController {
  /** Comment balloons are shown (when the document has comments). */
  show = true;
  readonly layer: HTMLDivElement;
  private anchors: Anchor[] = [];
  /** First paragraph id of each comment range → anchors starting there. */
  private byPara = new Map<string, Anchor[]>();
  private active: string | null = null;
  private marks: (Mark & { info: SelInfo | null })[] = [];
  private activeMark: string | null = null;
  /** Called with a mark's id when a click lands in it. */
  onMarkClick: ((id: string) => void) | null = null;
  private timer: ReturnType<typeof setTimeout> | null = null;
  private key = '';
  private offView: (() => void) | null = null;
  private offOverlay: (() => void) | null = null;

  constructor(private ed: DocxEditor) {
    this.layer = ed.host.ownerDocument.createElement('div');
    this.layer.className = 'snx-docx-balloons';
    this.layer.dataset['testid'] = 'docx-comments';
    ed.on('change', () => this.scheduleRefresh());
  }

  /** Called when a document is shown. */
  attach(): void {
    const view = this.ed.view;
    if (!view) return;
    this.offView?.();
    this.offOverlay?.();
    view.layer.append(this.layer);
    this.offView = view.addViewListener(() => this.paint());
    this.offOverlay = view.addOverlay((p) => this.overlay(p));
    view.scroll.addEventListener('click', (e) => {
      const s = this.ed.sel;
      // A click on the background around the pages keeps the caret where it was, so it names no mark.
      if (!s || !isCollapsed(s) || !(e.target as HTMLElement).closest('.snx-docx-page')) return;
      const at = s.focus;
      const hit = this.marks.find((mark) => mark.info?.from.para === at.para && mark.info.from.offset <= at.offset && at.offset < mark.info.to.offset);
      if (hit) this.onMarkClick?.(hit.id);
    });
    this.active = null;
    this.marks = [];
    this.activeMark = null;
    this.refresh();
  }

  hasComments(): boolean {
    return !!this.ed.doc?.comments?.length;
  }

  toggle(on = !this.show): void {
    this.show = on;
    this.applyGutter();
    this.key = '';
    this.paint();
    this.ed.view?.refreshOverlays();
  }

  revisionCount(): number {
    return this.ed.doc ? countRevisions(this.ed.doc) : 0;
  }

  /** Accept or reject every tracked change (one undo step). */
  resolveAll(mode: 'accept' | 'reject'): boolean {
    const ed = this.ed;
    if (!ed.isEditable() || !ed.doc || !this.revisionCount()) return false;
    const at = ed.sel ? filePos(ed.doc, ed.sel.focus) : undefined;
    const taken = this.draw([]);
    const r = resolveAllRevisions(ed.doc, mode);
    const changes = [...taken, ...r.changes, ...this.draw()];
    return ed.apply({ ...r, changes }, { label: mode === 'accept' ? 'Accept all changes' : 'Reject all changes', caret: r.caret ?? (at && drawnPos(ed.doc, at)) });
  }

  private scheduleRefresh(): void {
    if (!this.hasComments() && !this.marks.length) return;
    if (this.timer) clearTimeout(this.timer);
    this.timer = setTimeout(() => {
      this.timer = null;
      this.refresh();
    }, 250);
  }

  /** Recompute comment ranges and marks from the model (O(document)). */
  refresh(): void {
    const doc = this.ed.doc;
    this.anchors = [];
    this.byPara.clear();
    if (doc?.comments?.length) {
      const ranges = commentRanges(doc);
      for (const c of doc.comments) {
        const range = ranges.get(c.id) ?? (c.parent ? ranges.get(c.parent) : undefined);
        if (!range) continue;
        const a: Anchor = { c, range, info: selInfo(doc, { anchor: range.from, focus: range.to }) };
        this.anchors.push(a);
        const list = this.byPara.get(range.from.para);
        if (list) list.push(a);
        else this.byPara.set(range.from.para, [a]);
      }
    }
    if (doc && this.marks.length) {
      const drawn = new Map<string, FindMatch>();
      for (const p of paragraphs(doc.body.blocks)) for (const [id, [from, to]] of drawnRanges(p.inlines)) drawn.set(id, { para: p.id, from, to });
      for (const mark of this.marks) {
        const m = drawn.get(mark.id) ?? findQuote(doc, mark.quote, mark.paragraph);
        mark.info = m && selInfo(doc, { anchor: { para: m.para, offset: m.from }, focus: { para: m.para, offset: m.to } });
      }
    }
    this.applyGutter();
    this.key = '';
    this.paint();
    this.ed.view?.refreshOverlays();
  }

  /**
   * Highlight quotes where they read in the body (see findQuote), each in a CSS colour, and draw the changes they
   * carry; nothing is written to the file. Returns the ids whose quote is not in the body.
   */
  setMarks(marks: Mark[]): string[] {
    const { doc, sel } = this.ed;
    const [before, after] = [this.marks, marks].map((list) =>
      JSON.stringify(list.filter((mark) => mark.change).map(({ id, quote, paragraph, change }) => [id, quote, paragraph, change]))
    );
    this.marks = marks.map((mark) => ({ ...mark, change: mark.change && { ...mark.change }, info: null }));
    if (before !== after) {
      const at = doc && sel && [filePos(doc, sel.anchor), filePos(doc, sel.focus)];
      this.ed.relayout(this.draw());
      if (at) this.ed.setSelection(drawnPos(doc, at[0]), drawnPos(doc, at[1]), { keepPending: true });
    }
    this.refresh();
    return this.marks.filter((mark) => !mark.info).map((mark) => mark.id);
  }

  /**
   * Take back what is drawn and draw the changes of `marks`, in the model only and with no undo step. Undo and
   * accept / reject all work on the text without them, so they pass [] first and draw again after.
   */
  draw(marks: Mark[] = this.marks): Change[] {
    const doc = this.ed.doc;
    if (!doc?.trackAs) return [];
    const asRead = !doc.dirtyParts.has(doc.mainPart);
    const tx = new Tx(doc);
    for (const p of [...paragraphs(doc.body.blocks)]) {
      const inlines = withoutDrawn(p.inlines);
      if (p.drawn) {
        const { container, index } = locate(doc, p.id);
        tx.apply({ op: 'removeBlocks', container: container.id, index, count: 1 });
      } else if (inlines !== p.inlines) tx.apply({ op: 'setInlines', para: p.id, inlines });
    }
    for (const { id, quote, paragraph, change } of marks) {
      // Without an id it could not be told from a real change and taken back.
      const m = id && change && findQuote(doc, quote, paragraph);
      if (!m) continue;
      if (change.mode === 'insert_after') {
        const p = getParagraph(doc, m.para);
        const { container, index } = locate(doc, p.id);
        const numPr = change.numbered === false ? { numId: 0 } : p.props.numPr;
        const added = { ...emptyParagraph({ ...withoutExtra(p.props, 'w:pPrChange'), numPr, rPr: undefined }), drawn: id };
        let next = index + 1;
        for (let b = container.blocks[next]; b?.type === 'p' && b.drawn; b = container.blocks[next]) next++;
        tx.apply({ op: 'insertBlocks', container: container.id, index: next, blocks: [added] });
        tx.changes.push(...trackedReplace(doc, added.id, 0, 0, change.text, doc.trackAs, propsAt(p.inlines, m.to), id).changes);
      } else tx.changes.push(...trackedReplace(doc, m.para, m.from, m.to, change.text, doc.trackAs, undefined, id).changes);
    }
    // Nothing drawn is written, so a part that was as read still is.
    if (asRead) doc.dirtyParts.delete(doc.mainPart);
    return tx.changes;
  }

  /** Draw one mark stronger and the others fainter, and scroll to it; false when its quote is not in the body. */
  showMark(id: string | null): boolean {
    const info = this.marks.find((mark) => mark.id === id)?.info;
    this.activeMark = id;
    this.ed.view?.refreshOverlays();
    if (info) this.ed.reveal(info.from.para, info.from.offset);
    return !!info;
  }

  private applyGutter(): void {
    this.ed.view?.setGutter(this.show && this.anchors.length ? GUTTER : 0);
    this.layer.hidden = !(this.show && this.anchors.length);
  }

  private overlay(page: PageLayout): OverlayRect[] {
    const out: OverlayRect[] = [];
    const active = this.marks.some((mark) => mark.id === this.activeMark && mark.info) ? this.activeMark : null;
    for (const mark of this.marks) {
      for (const r of pageSelection(this.ed.engine!, mark.info, page)) {
        r.cls = 'snx-docx-mark' + (mark.id === active ? ' active' : active ? ' dim' : '');
        r.color = mark.color;
        out.push(r);
      }
    }
    if (!this.show) return out;
    for (const a of this.anchors) {
      if (a.c.parent) continue;
      for (const r of pageSelection(this.ed.engine!, a.info, page)) {
        r.cls = 'snx-docx-cmt-range' + (a.c.id === this.active ? ' active' : this.marks.length ? ' under-marks' : '');
        out.push(r);
      }
    }
    return out;
  }

  /** Build balloons for the pages around the viewport. */
  private paint(): void {
    const ed = this.ed;
    const view = ed.view;
    const engine = ed.engine;
    if (!view || !engine || !this.show || !this.anchors.length) {
      if (this.layer.firstChild) this.layer.replaceChildren();
      return;
    }
    const [a, b] = view.visibleRange();
    const from = Math.max(0, a - 1);
    const to = Math.min(engine.pages.length - 1, b + 1);
    let key = `${from}:${to}:${this.active}`;
    for (let i = from; i <= to; i++) key += ':' + (engine.pages[i] ? pageKey(engine.pages[i]) : '');
    if (key === this.key) return;
    this.key = key;
    const d = this.layer.ownerDocument;
    const items: { el: HTMLElement; y: number }[] = [];
    const seen = new Set<string>();
    for (let i = from; i <= to; i++) {
      const p = engine.pages[i];
      const box = view.pageBox(i);
      if (!p || !box) continue;
      for (const pl of p.lines) {
        const list = this.byPara.get(pl.pl.para.id);
        if (!list) continue;
        for (const an of list) {
          const off = an.range.from.offset;
          if (an.c.parent || seen.has(an.c.id) || off < pl.line.start || (off >= pl.line.end && !pl.line.last)) continue;
          seen.add(an.c.id);
          const el = this.balloon(d, an.c, an.range.from, an.range.to);
          el.style.left = box.left + box.w + 14 + 'px';
          items.push({ el, y: box.top + pl.y });
        }
      }
    }
    this.layer.replaceChildren(...items.map((x) => x.el));
    // Stack without overlaps (one layout read for all balloons).
    const heights = items.map((x) => x.el.offsetHeight || 56);
    let bottom = -Infinity;
    items.forEach((x, k) => {
      const y = Math.max(x.y, bottom + 6);
      x.el.style.top = y + 'px';
      bottom = y + heights[k];
    });
  }

  private balloon(d: Document, c: DocComment, from: Pos, to: Pos): HTMLElement {
    const el = d.createElement('div');
    el.className = 'snx-docx-balloon' + (c.id === this.active ? ' active' : '');
    el.dataset['testid'] = 'docx-comment';
    el.dataset['comment'] = c.id;
    const head = d.createElement('div');
    head.className = 'snx-docx-balloon-head';
    const who = d.createElement('b');
    who.textContent = c.author || this.ed.tr('Unknown author');
    head.append(who);
    if (c.date) {
      const when = d.createElement('span');
      const dt = new Date(c.date);
      when.textContent = isNaN(dt.getTime()) ? c.date : dt.toLocaleDateString();
      head.append(when);
    }
    const body = d.createElement('div');
    body.className = 'snx-docx-balloon-text';
    body.textContent = c.text;
    el.append(head, body);
    for (const r of this.anchors) {
      if (r.c.parent !== c.id) continue;
      const rep = d.createElement('div');
      rep.className = 'snx-docx-balloon-reply';
      const rw = d.createElement('b');
      rw.textContent = r.c.author || this.ed.tr('Unknown author');
      rep.append(rw, d.createTextNode(' ' + r.c.text));
      el.append(rep);
    }
    el.addEventListener('mousedown', (e) => {
      e.preventDefault();
      e.stopPropagation();
    });
    el.addEventListener('click', () => {
      this.active = c.id;
      this.key = '';
      this.ed.setSelection(from, to, { scroll: true });
      this.ed.view?.refreshOverlays();
      this.paint();
      this.ed.focus();
    });
    return el;
  }
}

const pageIds = new WeakMap<PageLayout, number>();
let pageSeq = 0;
/** Page objects are replaced when re-laid out: a per-object id tells whether balloons must be rebuilt. */
function pageKey(p: PageLayout): string {
  let id = pageIds.get(p);
  if (id === undefined) pageIds.set(p, (id = ++pageSeq));
  return String(id);
}
