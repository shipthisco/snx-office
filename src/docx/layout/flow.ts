/**
 * Block layout services shared by pagination and unpaginated flows (table cells, headers, footers), plus the
 * placement helpers that turn cached paragraph/table layouts into placed lines and decorations.
 */
import type { Block, Container, HeaderFooter, Paragraph, StyleContext, Table } from '../model';
import { ParagraphLayouter, type LayoutServices } from './para';
import { layoutTable, type RowBox, type TableLayout } from './table';
import type { BorderSpec, Decor, Flow, ParaLayout, PlacedLine } from './types';
import type { Band, FloatRef } from './floats';

export interface Sink {
  lines: PlacedLine[];
  decor: Decor[];
}

/** Paragraphs and tables of a block list in order, block wrappers (content controls) flattened, raw XML skipped. */
export function flattenBlocks(blocks: Block[], out: (Paragraph | Table)[] = []): (Paragraph | Table)[] {
  for (const b of blocks) {
    if (b.type === 'p' || b.type === 'tbl') out.push(b);
    else if (b.type === 'wrap') flattenBlocks(b.blocks, out);
  }
  return out;
}

/** Spacing between two consecutive paragraphs (Word adds after + before; contextual spacing drops them). */
export function gapBetween(prev: ParaLayout | null, cur: ParaLayout): number {
  if (!prev) return cur.spaceBefore;
  const same = prev.rp.styleId === cur.rp.styleId;
  const after = same && prev.rp.contextualSpacing ? 0 : prev.spaceAfter;
  const before = same && cur.rp.contextualSpacing ? 0 : cur.spaceBefore;
  return after + before;
}

export class BlockLayouter {
  readonly paras: ParagraphLayouter;
  private tables = new WeakMap<Table, TableLayout>();
  private hf = new WeakMap<Container, { sig: string; flow: Flow }>();
  gen = 0;

  constructor(readonly s: LayoutServices) {
    this.paras = new ParagraphLayouter(s);
  }

  /** Forget all cached layouts (styles/fonts changed). */
  clear(): void {
    this.gen++;
    this.paras.clear();
    this.tables = new WeakMap();
    this.hf = new WeakMap();
  }

  para(p: Paragraph, width: number, ctx?: StyleContext, numbered = true, bands?: Band[]): ParaLayout {
    return this.paras.layout(p, width, ctx, numbered, bands);
  }

  table(t: Table, avail: number, numbered = true): TableLayout {
    const c = this.tables.get(t);
    if (c && c.rev === t.rev && c.avail === avail && c.gen === this.gen && c.listVersion === this.s.doc.listVersion) return c;
    const tl = layoutTable(t, avail, {
      doc: this.s.doc,
      resolver: this.s.resolver,
      flow: (cell, width, tableStyle, conds) => this.flow(cell.blocks, width, { tableStyle, conds }, numbered),
    }, this.gen, c);
    this.tables.set(t, tl);
    return tl;
  }

  /** The cached layout of a table (whatever its revision), without laying it out. */
  cachedTable(t: Table): TableLayout | undefined {
    return this.tables.get(t);
  }

  /** Lay out blocks top to bottom without pagination. */
  flow(blocks: Block[], width: number, ctx?: StyleContext, numbered = true): Flow {
    const sink: Sink = { lines: [], decor: [] };
    let y = 0;
    let prev: ParaLayout | null = null;
    let floats: FloatRef[] | undefined;
    for (const b of flattenBlocks(blocks)) {
      if (b.type === 'p') {
        const pl = this.para(b, width, ctx, numbered);
        y += gapBetween(prev, pl);
        if (pl.floats) for (const f of pl.floats) (floats ??= []).push({ ...f, y });
        y = placeParaLines(pl, 0, pl.lines.length, 0, y, 0, width, sink);
        prev = pl;
      } else {
        if (prev) y += prev.spaceAfter;
        prev = null;
        const tl = this.table(b, width, numbered);
        for (let r = 0; r < tl.rows.length; r++) {
          const rb = tl.rows[r];
          placeRow(rb, tl.x, y, rb.height, sink, r === tl.rows.length - 1);
          y += rb.height;
        }
      }
    }
    if (prev) y += prev.spaceAfter;
    const out: Flow = { lines: sink.lines, decor: sink.decor, height: y };
    if (floats) out.floats = floats;
    return out;
  }

  /** Header/footer content, cached until one of its blocks changes. */
  headerFooter(hf: HeaderFooter, width: number): Flow {
    let sig = width + ':' + this.gen + ':' + this.s.doc.listVersion;
    for (const b of hf.blocks) sig += ',' + b.id + '@' + b.rev;
    const c = this.hf.get(hf);
    if (c && c.sig === sig) return c.flow;
    const flow = this.flow(hf.blocks, width, undefined, false);
    this.hf.set(hf, { sig, flow });
    return flow;
  }
}

/** Place lines [from, to) of a paragraph with its column's left edge at x and the first line top at y. Returns the bottom. */
export function placeParaLines(pl: ParaLayout, from: number, to: number, x: number, y: number, boxL: number, boxR: number, sink: Sink): number {
  const top = y;
  const startDecor = sink.decor.length;
  for (let i = from; i < to; i++) {
    const line = pl.lines[i];
    sink.lines.push({ line, pl, x, y, boxL, boxR });
    y += line.height;
  }
  const rp = pl.rp;
  if ((pl.shd || pl.borders) && to > from) {
    const l = x + rp.indLeft / 15;
    const r = x + pl.width - rp.indRight / 15;
    const d: Sink = { lines: [], decor: [] };
    if (pl.shd) d.decor.push({ t: 'rect', x: l, y: top, w: r - l, h: y - top, fill: '#' + pl.shd });
    const b = pl.borders;
    if (b) {
      if (from === 0) edgeDecor(d, b.top, l, top, r, top);
      if (to === pl.lines.length) edgeDecor(d, b.bottom, l, y, r, y);
      edgeDecor(d, b.left, l, top, l, y);
      edgeDecor(d, b.right, r, top, r, y);
    }
    sink.decor.splice(startDecor, 0, ...d.decor);
  }
  return y;
}

function edgeDecor(sink: Sink, spec: BorderSpec | null, x1: number, y1: number, x2: number, y2: number): void {
  if (spec) sink.decor.push({ t: 'line', x1, y1, x2, y2, width: spec.width, color: spec.color, style: spec.style });
}

export interface RowSlice {
  /** Per-cell content offsets: shown from `from[i]` up to (excluding) `to[i]`, px. */
  from: number[];
  to: number[];
}

/**
 * Place one table row (or a slice of a split row) with the table's left edge at tx and the row top at y.
 * `drawBottom` draws the cells' bottom borders (last row, or a row cut at a page end).
 */
export function placeRow(rb: RowBox, tx: number, y: number, height: number, sink: Sink, drawBottom: boolean, slice?: RowSlice): void {
  const n = rb.cells.length;
  for (let i = 0; i < n; i++) {
    const c = rb.cells[i];
    const x = tx + c.x;
    if (c.shd) sink.decor.push({ t: 'rect', x, y, w: c.w, h: height, fill: '#' + c.shd });
  }
  for (let i = 0; i < n; i++) {
    const c = rb.cells[i];
    const x = tx + c.x;
    edgeDecor(sink, c.top, x, y, x + c.w, y);
    edgeDecor(sink, c.left, x, y, x, y + height);
    if (i === n - 1) edgeDecor(sink, c.right, x + c.w, y, x + c.w, y + height);
    if (drawBottom || (slice && slice.to[i] < c.flow.height)) edgeDecor(sink, c.bottom, x, y + height, x + c.w, y + height);
    if (c.vMerge === 'continue') continue;
    const from = slice ? slice.from[i] : 0;
    const to = slice ? slice.to[i] : Infinity;
    let dy = y + (from === 0 ? c.padT : 0) - from;
    if (!slice && c.rowSpan === 1 && c.vAlign !== 'top') {
      const free = height - c.need;
      if (free > 0) dy += c.vAlign === 'bottom' ? free : free / 2;
    }
    const cx = x + c.padL;
    const boxR = x + c.w - c.padR;
    for (const d of c.flow.decor) {
      const dTop = d.t === 'rect' ? d.y : Math.min(d.y1, d.y2);
      if (dTop < from - 0.5 || dTop >= to) continue;
      if (d.t === 'rect') sink.decor.push({ ...d, x: d.x + cx, y: d.y + dy });
      else sink.decor.push({ ...d, x1: d.x1 + cx, x2: d.x2 + cx, y1: d.y1 + dy, y2: d.y2 + dy });
    }
    for (const pl of c.flow.lines) {
      if (pl.y < from - 0.5 || pl.y >= to) continue;
      sink.lines.push({ line: pl.line, pl: pl.pl, x: pl.x + cx, y: pl.y + dy, boxL: cx + (pl.boxL - 0), boxR: Math.min(boxR, cx + pl.boxR) });
    }
  }
}

/** Height still needed by a row whose cells already showed `from` px of content. */
export function rowRemaining(rb: RowBox, from: number[] | null): number {
  if (!from) return rb.height;
  let h = 0;
  rb.cells.forEach((c, i) => {
    if (c.vMerge === 'continue') return;
    const f = from[i] ?? 0;
    const rest = c.flow.height - f;
    if (rest > 0.5) h = Math.max(h, rest + (f === 0 ? c.padT : 0) + c.padB);
  });
  return h;
}

/**
 * Cut a row to fit `avail` px: each cell shows whole lines up to the cut. With `force`, at least one line per
 * unfinished cell is shown (a line taller than the page).
 */
export function cutRow(rb: RowBox, from: number[] | null, avail: number, force: boolean): { slice: RowSlice; done: boolean; progressed: boolean } {
  const f0 = from ?? rb.cells.map(() => 0);
  const to: number[] = [];
  let done = true;
  let progressed = false;
  rb.cells.forEach((c, i) => {
    const f = f0[i] ?? 0;
    if (c.vMerge === 'continue') {
      to.push(f);
      return;
    }
    const room = avail - (f === 0 ? c.padT : 0) - c.padB;
    let cut = c.flow.height;
    let first: PlacedLine | undefined;
    for (const pl of c.flow.lines) {
      if (pl.y < f - 0.5) continue;
      first ??= pl;
      if (pl.y + pl.line.height > f + room + 0.01) {
        cut = pl.y;
        break;
      }
    }
    if (cut <= f + 0.01 && force && first) cut = first.y + first.line.height;
    if (cut > f + 0.01) progressed = true;
    if (cut < c.flow.height - 0.5) done = false;
    to.push(cut);
  });
  return { slice: { from: f0, to }, done, progressed };
}
