/**
 * Incremental, time-sliced layout engine.
 *
 * - Pages are produced one at a time by the Paginator from resumable start states.
 * - `ensure(n)` lays out synchronously until n pages exist (the visible ones); `schedule()` continues in
 *   ~8 ms slices on a MessageChannel so the UI stays responsive and the page count grows as pages arrive.
 * - `invalidate(changes)` (the Change records returned by model ops) restarts layout at the page where the
 *   earliest changed block starts. While re-laying out, as soon as a new page starts at the same block/line as an
 *   old page past the changed range, the remaining old pages are reused as they are (renumbered): a keystroke
 *   costs the edited paragraph plus one or two pages, not the document.
 */
import type { Block, Change, DocxDocument, Paragraph, Table } from '../model';
import { ListLabeler, StyleResolver, sections } from '../model';
import { BlockLayouter, flattenBlocks } from './flow';
import { defaultMeasurer, type Measurer } from './measure';
import { Paginator, type FlatBody } from './paginate';
import type { PageLayout, PageStart } from './types';
import type { TableLayout } from './table';

export interface EngineOptions {
  measurer?: Measurer;
  resolver?: StyleResolver;
  labeler?: ListLabeler;
  /** Time budget per background slice, ms. */
  sliceMs?: number;
}

export interface LayoutUpdate {
  /** Lowest page index whose layout changed (pages before it are untouched). */
  from: number;
  count: number;
  done: boolean;
}

/**
 * Old pages that a restarted pass may converge onto. When an edit arrives while an earlier pass is unfinished, the
 * candidates are made of consecutive segments of different generations: the unfinished pass's pages (valid up to
 * its frontier) followed by the older pages it had not replaced yet. A reuse must stop at the end of its segment
 * and continue from that segment's frontier.
 */
interface Segment {
  /** Exclusive end index in `old`. */
  end: number;
  /** Where layout continues after the segment, and whether the document ended there. */
  frontier: PageStart | null;
  done: boolean;
}

interface Converge {
  old: PageLayout[];
  byBlock: Map<Block, number[]>;
  segs: Segment[];
  /** Candidates before this index were already reused. */
  minIdx: number;
  dirtyTo: number;
  /**
   * When the last dirty block is a table edited in a few rows: that table and the last changed row (new row
   * indexes). Pages starting at a later, unchanged row of it may be reused.
   */
  rowTable: Block | null;
  rowTo: number;
  labelsOk: boolean;
}

const now = (): number => (typeof performance !== 'undefined' ? performance.now() : Date.now());

export class LayoutEngine {
  readonly resolver: StyleResolver;
  readonly labeler: ListLabeler;
  readonly measurer: Measurer;
  readonly blocks: BlockLayouter;
  pages: PageLayout[] = [];
  done = false;
  onUpdate: ((u: LayoutUpdate) => void) | null = null;

  private body!: FlatBody;
  private topToFlat: number[] = [];
  private flatIndex = new Map<Block, number>();
  private bodyVersion = -1;
  private paginator!: Paginator;
  private frontier: PageStart | null = null;
  private needFull = true;
  private pending: Change[] = [];
  private converge: Converge | null = null;
  private updateFrom = Infinity;
  private labelTexts = new Map<string, string>();
  private labelVersion = -1;
  private sliceMs: number;
  private scheduled = false;
  private destroyed = false;
  private channel: MessageChannel | null = null;
  /** Last layout of each table that pagination placed. */
  private seenTables = new WeakMap<Table, TableLayout>();

  constructor(readonly doc: DocxDocument, opts: EngineOptions = {}) {
    this.measurer = opts.measurer ?? defaultMeasurer();
    this.resolver = opts.resolver ?? new StyleResolver(doc);
    this.labeler = opts.labeler ?? new ListLabeler(doc, this.resolver);
    this.blocks = new BlockLayouter({ doc, resolver: this.resolver, labeler: this.labeler, measurer: this.measurer });
    this.sliceMs = opts.sliceMs ?? 8;
  }

  // ------------------------------------------------------------------ invalidation

  /** Record model changes; layout restarts lazily at the earliest affected page. */
  invalidate(changes: Change[]): void {
    for (const c of changes) {
      if (c.root !== this.doc.mainPart) {
        this.needFull = true;
        return;
      }
    }
    this.pending.push(...changes);
  }

  /** Styles, numbering definitions, theme or fonts changed: forget every cached layout. */
  invalidateAll(): void {
    this.resolver.invalidate();
    this.labeler.invalidate();
    this.blocks.clear();
    this.needFull = true;
  }

  /** Re-lay out everything (cached paragraph layouts are kept). */
  relayout(): void {
    this.needFull = true;
  }

  // ------------------------------------------------------------------ driving

  /** Lay out synchronously until at least `count` pages exist (or the document ends). */
  ensure(count: number): void {
    this.prepare();
    let stepped = false;
    while (!this.done && this.pages.length < count) {
      this.step();
      stepped = true;
    }
    if (stepped) this.emit();
  }

  /** Lay out synchronously until the page containing body flat index `flat` exists. */
  ensureFlat(flat: number): void {
    this.prepare();
    let stepped = false;
    while (!this.done && (!this.frontier || this.frontier.flat <= flat)) {
      this.step();
      stepped = true;
    }
    if (stepped) this.emit();
  }

  /** Lay out the whole document synchronously. */
  layoutAll(): void {
    this.ensure(Infinity);
  }

  /** Continue layout in the background. */
  schedule(): void {
    if (this.scheduled || this.destroyed) return;
    if (this.done && !this.needFull && !this.pending.length) return;
    this.scheduled = true;
    const run = (): void => {
      this.scheduled = false;
      if (this.destroyed) return;
      const t0 = now();
      this.prepare();
      let stepped = false;
      while (!this.done && now() - t0 < this.sliceMs) {
        this.step();
        stepped = true;
      }
      if (stepped) this.emit();
      if (!this.done) this.schedule();
    };
    if (typeof MessageChannel !== 'undefined') {
      if (!this.channel) {
        this.channel = new MessageChannel();
        this.channel.port1.onmessage = () => this.runQueued?.();
      }
      this.runQueued = run;
      this.channel.port2.postMessage(0);
    } else setTimeout(run, 0);
  }
  private runQueued: (() => void) | null = null;

  destroy(): void {
    this.destroyed = true;
    this.channel?.port1.close();
    this.channel = null;
    this.onUpdate = null;
  }

  // ------------------------------------------------------------------ queries

  /** Flattened body index of a block (paragraph in a cell → its table), or -1. */
  flatOf(blockId: string): number {
    this.prepareBody();
    const ix = this.doc.index;
    let b = ix.blocks.get(blockId);
    for (let guard = 0; b && guard < 64; guard++) {
      const f = this.flatIndex.get(b);
      if (f !== undefined) return f;
      const c = ix.parent.get(b.id);
      if (!c) return -1;
      const owner = ix.owner.get(c.id);
      b = owner ? ix.blocks.get(owner) : undefined;
    }
    return -1;
  }

  /** Index of the page on which body block `flat` starts (pages laid out so far), or -1. */
  pageIndexForFlat(flat: number): number {
    const pages = this.pages;
    let lo = 0;
    let hi = pages.length - 1;
    let ans = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const s = pages[mid].start;
      if (s.flat < flat || (s.flat === flat && s.line === 0 && !s.sub)) {
        ans = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    return ans;
  }

  flatBody(): FlatBody {
    this.prepareBody();
    return this.body;
  }

  // ------------------------------------------------------------------ internals

  private emit(): void {
    const from = this.updateFrom === Infinity ? this.pages.length : this.updateFrom;
    this.updateFrom = Infinity;
    this.onUpdate?.({ from, count: this.pages.length, done: this.done });
  }

  private prepareBody(): void {
    if (this.bodyVersion === this.doc.listVersion && this.body) return;
    this.bodyVersion = this.doc.listVersion;
    const items: (Paragraph | Table)[] = [];
    const section: number[] = [];
    const spans = sections(this.doc);
    const top = this.doc.body.blocks;
    this.topToFlat = new Array<number>(top.length + 1);
    let si = 0;
    for (let i = 0; i < top.length; i++) {
      while (si < spans.length - 1 && i > spans[si].end) si++;
      this.topToFlat[i] = items.length;
      const n0 = items.length;
      flattenBlocks([top[i]], items);
      for (let k = n0; k < items.length; k++) section.push(si);
    }
    this.topToFlat[top.length] = items.length;
    this.flatIndex = new Map();
    items.forEach((b, i) => this.flatIndex.set(b, i));
    this.body = { items, section, spans };
    this.paginator = new Paginator(this.doc, this.blocks, this.body, this.seenTables);
  }

  private labelsChanged(touched: Set<string>): boolean {
    if (this.labelVersion === this.doc.listVersion) return false;
    this.labelVersion = this.doc.listVersion;
    const now = this.labeler.all();
    let changed = false;
    const next = new Map<string, string>();
    for (const [id, l] of now) {
      next.set(id, l.text);
      const old = this.labelTexts.get(id);
      if (old !== undefined && old !== l.text && !touched.has(id)) changed = true;
    }
    for (const [id] of this.labelTexts) if (!next.has(id) && !touched.has(id) && this.doc.index.blocks.has(id)) changed = true;
    this.labelTexts = next;
    return changed;
  }

  private prepare(): void {
    this.prepareBody();
    if (this.needFull) {
      this.needFull = false;
      this.pending = [];
      this.converge = null;
      this.pages = [];
      this.done = false;
      this.frontier = this.paginator.firstStart();
      this.updateFrom = 0;
      this.labelsChanged(new Set());
      return;
    }
    if (!this.pending.length) return;
    const changes = this.pending;
    this.pending = [];
    let from = Infinity;
    let to = -1;
    const touched = new Set<string>();
    for (const c of changes) {
      const f = this.topToFlat[Math.max(0, Math.min(c.topIndex, this.topToFlat.length - 1))] ?? 0;
      from = Math.min(from, f);
      to = Math.max(to, f);
      for (const id of c.ids) {
        touched.add(id);
        const g = this.flatOf(id);
        if (g >= 0) {
          from = Math.min(from, g);
          to = Math.max(to, g);
        }
      }
    }
    const labelsOk = !this.labelsChanged(touched);
    if (from === Infinity) return;
    // Edits inside a table: restart at the first changed row and allow converging after the last one.
    let fromRow = 0;
    let toRow = Infinity;
    const fromItem = this.body.items[from];
    const toItem = this.body.items[to];
    if (fromItem?.type === 'tbl') {
      const d = this.tableDiff(fromItem);
      fromRow = d.first;
      if (to === from) toRow = d.last;
    } else if (toItem?.type === 'tbl') toRow = this.tableDiff(toItem).last;
    const fr = this.frontier;
    const notReached = !this.done && !!fr && (from > fr.flat || (from === fr.flat && fr.line === 0 && !fr.sub));
    const prev = this.converge;
    if (notReached) {
      // The running pass has not reached the change yet; just make sure it does not converge before it.
      if (prev) {
        if (to > prev.dirtyTo) prev.rowTable = null;
        else if (to === prev.dirtyTo) prev.rowTo = Infinity;
        prev.dirtyTo = Math.max(prev.dirtyTo, to);
        prev.labelsOk = prev.labelsOk && labelsOk;
      }
      return;
    }
    let k: number;
    if (fromRow > 0) k = this.pageBefore(from, fromRow);
    else {
      k = this.pageIndexForFlat(from);
      if (k > 0 && this.pages[k].start.flat === from) k--;
    }
    if (k < 0) k = 0;
    const old = this.pages.slice(k);
    const segs: Segment[] = [{ end: old.length, frontier: this.frontier, done: this.done }];
    let all = old;
    if (prev) {
      all = old.concat(prev.old.slice(prev.minIdx));
      for (const sg of prev.segs) if (sg.end > prev.minIdx) segs.push({ ...sg, end: sg.end - prev.minIdx + old.length });
    }
    const byBlock = new Map<Block, number[]>();
    all.forEach((p, i) => {
      if (!p.start.block) return;
      const l = byBlock.get(p.start.block);
      if (l) l.push(i);
      else byBlock.set(p.start.block, [i]);
    });
    let rowTable: Block | null = toItem?.type === 'tbl' && toRow !== Infinity ? toItem : null;
    if (prev && prev.dirtyTo > to) rowTable = null;
    else if (prev && prev.dirtyTo === to) toRow = Infinity;
    this.converge = {
      old: all,
      byBlock,
      segs,
      minIdx: 0,
      dirtyTo: Math.max(to, prev ? prev.dirtyTo : -1),
      rowTable,
      rowTo: toRow,
      labelsOk: labelsOk && (!prev || prev.labelsOk),
    };
    this.pages.length = k;
    this.done = false;
    this.frontier = k === 0 ? this.paginator.firstStart() : this.refreshStart(old[0].start);
    this.updateFrom = Math.min(this.updateFrom, k);
  }

  private refreshStart(s: PageStart): PageStart {
    const block = this.body.items[s.flat] ?? null;
    const row = block && block.type === 'tbl' ? (block.rows[s.line] ?? null) : null;
    const out: PageStart = { ...s, block, blockRev: block ? block.rev : 0, row };
    // A wrapped continuation is only valid for the paragraph revision it was laid out for.
    if (out.pl && (out.pl.para !== block || out.pl.rev !== block.rev)) delete out.pl;
    return out;
  }

  /** Index of the last page that starts before row `row` of the body table at `flat`. */
  private pageBefore(flat: number, row: number): number {
    const pages = this.pages;
    let lo = 0;
    let hi = pages.length - 1;
    let ans = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const s = pages[mid].start;
      if (s.flat < flat || (s.flat === flat && s.line < row)) {
        ans = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    return ans;
  }

  /**
   * Which rows of a table changed since pagination last placed it: [first, last] in the new row indexes (the table
   * is re-laid out here, reusing unchanged row boxes, and cached for the paginator). Whole table when unknown.
   */
  private tableDiff(t: Table): { first: number; last: number } {
    const old = this.seenTables.get(t);
    if (!old) return { first: 0, last: Infinity };
    const cur = this.blocks.table(t, old.avail);
    const a = old.rows;
    const b = cur.rows;
    if (cur.x !== old.x || cur.w !== old.w || cur.headerRows !== old.headerRows) return { first: 0, last: Infinity };
    let first = 0;
    while (first < a.length && first < b.length && a[first] === b[first]) first++;
    let ia = a.length - 1;
    let ib = b.length - 1;
    while (ia >= first && ib >= first && a[ia] === b[ib]) {
      ia--;
      ib--;
    }
    // Header rows repeat on every page of the table.
    if (first < cur.headerRows) return { first: 0, last: Infinity };
    return { first, last: ib };
  }

  private step(): void {
    if (!this.frontier) {
      this.done = true;
      return;
    }
    const { page, next } = this.paginator.layoutPage(this.frontier);
    this.pages.push(page);
    this.updateFrom = Math.min(this.updateFrom, page.index);
    if (!next) {
      this.done = true;
      this.frontier = null;
      this.converge = null;
      return;
    }
    this.frontier = next;
    if (this.converge) this.tryConverge(next);
  }

  private tryConverge(next: PageStart): void {
    const c = this.converge!;
    // A paragraph continued around floats depends on the previous page's layout: not a safe reuse point.
    if (!c.labelsOk || !next.block || next.pl) return;
    // Inside the edited table, past its last changed row: match old pages by row identity.
    const inTable = next.flat === c.dirtyTo && next.block === c.rowTable && next.line > c.rowTo && !!next.row;
    if (next.flat <= c.dirtyTo && !inTable) return;
    const cands = c.byBlock.get(next.block);
    if (!cands) return;
    let o = -1;
    for (const i of cands) {
      if (i < c.minIdx) continue;
      const s = c.old[i].start;
      const same = inTable ? s.row === next.row : s.line === next.line && s.blockRev === next.block.rev;
      if (same && !s.pl && s.section === next.section && sameSub(s.sub, next.sub)) {
        o = i;
        break;
      }
    }
    if (o < 0) return;
    const first = c.old[o];
    const idxDelta = this.pages.length - first.index;
    if (idxDelta % 2 !== 0 && this.doc.settings.evenAndOddHeaders) return;
    // The page that would start here must also have the same section-relative position (first-page headers).
    if (first.pageInSection !== next.pageInSection && (first.pageInSection === 0 || next.pageInSection === 0)) return;
    const flatDelta = next.flat - first.start.flat;
    // Rows inserted/removed before the reuse point shift the row indexes of the edited table.
    const lineDelta = inTable ? next.line - first.start.line : 0;
    const seg = c.segs.find((sg) => o < sg.end) ?? c.segs[c.segs.length - 1];
    const reused = c.old.slice(o, seg.end);
    let prev: PageLayout | undefined = this.pages[this.pages.length - 1];
    for (const p of reused) {
      p.index += idxDelta;
      if (p === first) {
        p.pageInSection = next.pageInSection;
        p.number = next.number;
      } else if (prev && p.section === prev.section) {
        p.pageInSection = prev.pageInSection + 1;
        p.number = prev.number + 1;
      } else {
        p.pageInSection = 0;
        p.number = this.sectionStartNumber(p.section, (prev?.number ?? 0) + 1);
      }
      p.start = { ...p.start, flat: p.start.flat + flatDelta, index: p.index, pageInSection: p.pageInSection, number: p.number };
      // Pages inside the edited table: their rows are unchanged, the table's revision is the new one.
      if (inTable && p.start.block === next.block) p.start = { ...p.start, line: p.start.line + lineDelta, blockRev: next.block.rev };
      p.lastFlat += flatDelta;
      this.pages.push(p);
      prev = p;
    }
    if (seg.done || !seg.frontier) {
      this.done = true;
      this.frontier = null;
    } else {
      const f = seg.frontier;
      const same = !!prev && f.section === prev.section;
      const pis = same ? prev!.pageInSection + 1 : 0;
      const num = same ? prev!.number + 1 : this.sectionStartNumber(f.section, (prev?.number ?? 0) + 1);
      const fl = inTable && f.block === next.block ? f.line + lineDelta : f.line;
      this.frontier = this.refreshStart({ ...f, flat: f.flat + flatDelta, line: fl, index: this.pages.length, pageInSection: pis, number: num });
    }
    // Older segments after this one stay candidates for converging again further down.
    c.minIdx = seg.end;
    if (this.done || c.minIdx >= c.old.length) this.converge = null;
  }

  private sectionStartNumber(section: number, fallback: number): number {
    const v = this.body.spans[section]?.section.pgNumType?.['w:start'];
    const n = v != null ? parseInt(v, 10) : NaN;
    return Number.isFinite(n) ? n : fallback;
  }
}

function sameSub(a: number[] | null, b: number[] | null): boolean {
  if (!a || !b) return a === b;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (Math.abs(a[i] - b[i]) > 0.01) return false;
  return true;
}
