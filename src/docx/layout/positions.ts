/**
 * Mapping between model positions ({para, offset}) and page coordinates (px, unscaled page space):
 * caret rectangles, hit testing and selection rectangles. Everything is computed from layout data (no DOM),
 * touching only the pages involved.
 */
import type { DocxDocument, Pos } from '../model';
import { paragraphsInRange, orderPos } from '../model';
import type { LayoutEngine } from './engine';
import type { Measurer } from './measure';
import type { Frag, Line, PageLayout, PageRect, PlacedLine } from './types';

export type Part = 'body' | 'header' | 'footer';

export interface LineHit {
  page: number;
  pl: PlacedLine;
  part: Part;
}

export interface CaretRect {
  page: number;
  x: number;
  y: number;
  h: number;
}

export interface HitResult {
  pos: Pos;
  page: number;
  part: Part;
  /** Header/footer part path when part !== 'body'. */
  partPath?: string;
  /** The point was inside the line's box (not snapped from outside). */
  inside: boolean;
}

/** Lines of a page's header/footer translated into page coordinates. */
export function partLines(page: PageLayout, part: 'header' | 'footer'): PlacedLine[] {
  const hf = page[part];
  if (!hf) return [];
  const dx = page.left;
  const dy = hf.y;
  return hf.flow.lines.map((l) => ({ ...l, x: l.x + dx, y: l.y + dy, boxL: l.boxL + dx, boxR: l.boxR + dx }));
}

function lineHas(pl: PlacedLine, off: number): boolean {
  const l = pl.line;
  return (off >= l.start && off < l.end) || (off === l.end && l.last);
}

/** Which part a paragraph belongs to: 'body' or a header/footer part path. */
export function partOf(doc: DocxDocument, paraId: string): string {
  const ix = doc.index;
  let id = paraId;
  for (let guard = 0; guard < 64; guard++) {
    const c = ix.parent.get(id);
    if (!c) return 'body';
    if (c === doc.body) return 'body';
    if (doc.headerFooters.has(c.id)) return c.id;
    const owner = ix.owner.get(c.id);
    if (!owner) return 'body';
    id = owner;
  }
  return 'body';
}

/** The placed line showing `pos`. Header/footer positions resolve on `pageHint` (or the first page using that part). */
export function findLine(engine: LayoutEngine, pos: Pos, pageHint?: number): LineHit | null {
  const doc = engine.doc;
  const part = partOf(doc, pos.para);
  if (part !== 'body') {
    const order = pageHint != null ? [pageHint, ...engine.pages.keys()] : [...engine.pages.keys()];
    for (const i of order) {
      const page = engine.pages[i];
      if (!page) continue;
      for (const which of ['header', 'footer'] as const) {
        if (page[which]?.part !== part) continue;
        for (const pl of partLines(page, which)) if (pl.pl.para.id === pos.para && lineHas(pl, pos.offset)) return { page: i, pl, part: which };
      }
    }
    return null;
  }
  const f = engine.flatOf(pos.para);
  if (f < 0) return null;
  let k = engine.pageIndexForFlat(f);
  if (k < 0) k = 0;
  let fallback: LineHit | null = null;
  for (let i = k; i < engine.pages.length; i++) {
    const page = engine.pages[i];
    if (page.start.flat > f) break;
    for (const pl of page.lines) {
      if (pl.pl.para.id !== pos.para) continue;
      if (lineHas(pl, pos.offset)) return { page: i, pl, part: 'body' };
      fallback = { page: i, pl, part: 'body' };
    }
  }
  return fallback;
}

/** Width of the first k characters of a text fragment, including justification and letter spacing. */
export function prefixWidth(m: Measurer, f: Frag, k: number): number {
  if (k <= 0) return 0;
  if (k >= f.text.length) return f.w;
  const s = f.text.slice(0, k);
  let w = m.width(f.font, s) + f.letterSpacing * k;
  if (f.wordSpacing) for (let i = 0; i < k; i++) if (s.charCodeAt(i) === 32) w += f.wordSpacing;
  return w;
}

/** Page x of a paragraph offset on a placed line. */
export function xForOffset(m: Measurer, pl: PlacedLine, off: number): number {
  const line = pl.line;
  if (line.bidi !== undefined) return pl.x + bidiX(m, line, off);
  let x = line.left;
  for (const f of line.frags) {
    if (off < f.start) break;
    if (off >= f.end) {
      x = f.x + f.w;
      continue;
    }
    x = f.x + (f.kind === 'text' ? prefixWidth(m, f, off - f.start) : 0);
    break;
  }
  return pl.x + x;
}

/** Paragraph offset nearest to page x on a placed line. */
export function offsetAtX(m: Measurer, pl: PlacedLine, x: number): number {
  const line = pl.line;
  const xr = x - pl.x;
  if (line.bidi !== undefined) return bidiOffset(m, line, xr);
  const frags = line.frags;
  let lastEnd = line.start;
  for (const f of frags) {
    if (f.kind === 'label') continue;
    if (f.kind === 'break') return f.start;
    if (xr < f.x + f.w || f === frags[frags.length - 1]) {
      if (xr <= f.x) return f.start;
      if (f.kind !== 'text') return xr < f.x + f.w / 2 ? f.start : f.end;
      if (xr >= f.x + f.w) return endOf(line, f);
      // Binary search the character boundary nearest to xr.
      let lo = 0;
      let hi = f.text.length;
      while (hi - lo > 1) {
        const mid = (lo + hi) >> 1;
        if (f.x + prefixWidth(m, f, mid) <= xr) lo = mid;
        else hi = mid;
      }
      const a = f.x + prefixWidth(m, f, lo);
      const b = f.x + prefixWidth(m, f, hi);
      const k = xr - a <= b - xr ? lo : hi;
      return k >= f.text.length ? endOf(line, f) : f.start + k;
    }
    lastEnd = f.end;
  }
  return line.last ? line.end : Math.max(line.start, lastEnd);
}

// ---------------------------------------------------------------- bidi lines (fragments not in x order)

/** Line-relative x of a logical offset: right-to-left fragments run from their right edge. */
function bidiX(m: Measurer, line: Line, off: number): number {
  let before: Frag | null = null;
  for (const f of line.frags) {
    if (f.kind === 'label') continue;
    if (off >= f.start && off < f.end) {
      const w = f.kind === 'text' ? prefixWidth(m, f, off - f.start) : 0;
      return f.rtl ? f.x + f.w - w : f.x + w;
    }
    if (f.end <= off) before = f;
  }
  if (!before) return line.left;
  return before.rtl ? before.x : before.x + before.w;
}

/** Logical offset nearest to line-relative x on a bidi line. */
function bidiOffset(m: Measurer, line: Line, xr: number): number {
  let best: Frag | null = null;
  let bestD = Infinity;
  for (const f of line.frags) {
    if (f.kind === 'label') continue;
    if (f.kind === 'break') {
      if (!best) best = f;
      continue;
    }
    const d = xr < f.x ? f.x - xr : xr > f.x + f.w ? xr - f.x - f.w : 0;
    if (d < bestD) {
      bestD = d;
      best = f;
    }
  }
  if (!best) return line.start;
  const f = best;
  if (f.kind === 'break') return f.start;
  // Distance from the fragment's leading edge (right edge for right-to-left text).
  const d = Math.max(0, Math.min(f.w, f.rtl ? f.x + f.w - xr : xr - f.x));
  if (f.kind !== 'text') return d < f.w / 2 ? f.start : f.end;
  let lo = 0;
  let hi = f.text.length;
  while (hi - lo > 1) {
    const mid = (lo + hi) >> 1;
    if (prefixWidth(m, f, mid) <= d) lo = mid;
    else hi = mid;
  }
  const k = d - prefixWidth(m, f, lo) <= prefixWidth(m, f, hi) - d ? lo : hi;
  return k >= f.text.length ? endOf(line, f) : f.start + k;
}

/**
 * Visual segments [x, x + w) (line-relative) covering logical range [s, e) on a line; one per fragment on bidi
 * lines, where a logical range can be visually discontinuous.
 */
export function bidiSegments(m: Measurer, line: Line, s: number, e: number): { x: number; w: number }[] {
  const out: { x: number; w: number }[] = [];
  for (const f of line.frags) {
    if (f.kind === 'label' || f.kind === 'break' || f.end <= s || f.start >= e) continue;
    const a = Math.max(s, f.start) - f.start;
    const b = Math.min(e, f.end) - f.start;
    const wa = f.kind === 'text' ? prefixWidth(m, f, a) : a > 0 ? f.w : 0;
    const wb = f.kind === 'text' ? prefixWidth(m, f, b) : b > 0 ? f.w : 0;
    const x1 = f.rtl ? f.x + f.w - wb : f.x + wa;
    if (wb > wa) out.push({ x: x1, w: wb - wa });
  }
  return out;
}

function endOf(line: PlacedLine['line'], f: Frag): number {
  if (f.end < line.end || line.last) return f.end;
  // A soft-wrapped line: stay on this line (before its trailing space) rather than jump to the next line start.
  return f.text.endsWith(' ') ? f.end - 1 : f.end;
}

/** Caret rectangle for a position (page coordinates). */
export function caretRect(engine: LayoutEngine, pos: Pos, pageHint?: number): CaretRect | null {
  const hit = findLine(engine, pos, pageHint);
  if (!hit) return null;
  const { pl } = hit;
  const x = xForOffset(engine.measurer, pl, pos.offset);
  // Caret height: the font box around the baseline, not the whole (possibly spaced) line.
  const line = pl.line;
  let asc = 0;
  let desc = 0;
  for (const f of line.frags) {
    if (f.kind === 'image') continue;
    asc = Math.max(asc, f.font.ascent);
    desc = Math.max(desc, f.font.descent);
  }
  if (!asc) {
    asc = line.baseline;
    desc = Math.max(0, line.height - line.baseline);
  }
  return { page: hit.page, x, y: pl.y + line.baseline - asc, h: asc + desc };
}

/** Model position under a point on page `pageIndex` (page coordinates). */
export function hitTest(engine: LayoutEngine, pageIndex: number, x: number, y: number): HitResult | null {
  const page = engine.pages[pageIndex];
  if (!page) return null;
  let part: Part = 'body';
  let lines = page.lines;
  if (page.header && y < page.top && page.header.flow.lines.length) {
    part = 'header';
    lines = partLines(page, 'header');
  } else if (page.footer && y > page.bottom && page.footer.flow.lines.length) {
    part = 'footer';
    lines = partLines(page, 'footer');
  }
  if (!lines.length) return null;
  let best: PlacedLine | null = null;
  let bestScore = Infinity;
  for (const pl of lines) {
    const top = pl.y;
    const bot = pl.y + pl.line.height;
    const dy = y < top ? top - y : y >= bot ? y - bot + 0.001 : 0;
    const dx = x < pl.boxL ? pl.boxL - x : x > pl.boxR ? x - pl.boxR : 0;
    const score = dy * 4 + dx;
    if (score < bestScore) {
      bestScore = score;
      best = pl;
      if (score === 0) break;
    }
  }
  if (!best) return null;
  const offset = offsetAtX(engine.measurer, best, x);
  const res: HitResult = { pos: { para: best.pl.para.id, offset }, page: pageIndex, part, inside: bestScore === 0 };
  if (part !== 'body') res.partPath = page[part]!.part;
  return res;
}

/**
 * Selection rectangles for the range between two positions (any order), one per line segment, on pages that
 * are laid out. Lines whose selection reaches past their end get a small extra width for the paragraph mark.
 */
export function selectionRects(engine: LayoutEngine, a: Pos, b: Pos, pageHint?: number): PageRect[] {
  const doc = engine.doc;
  const [from, to] = orderPos(doc, a, b);
  if (from.para === to.para && from.offset === to.offset) return [];
  const paras = paragraphsInRange(doc, from, to);
  const ids = new Set(paras.map((p) => p.id));
  const m = engine.measurer;
  const out: PageRect[] = [];
  const emit = (page: number, pl: PlacedLine): void => {
    const id = pl.pl.para.id;
    if (!ids.has(id)) return;
    const l = pl.line;
    const s = id === from.para ? from.offset : 0;
    const e = id === to.para ? to.offset : Infinity;
    if (e < l.start || s > l.end || (s === l.end && !l.last)) return;
    if (e === l.start && l.start !== l.end) return;
    if (l.bidi !== undefined) {
      for (const seg of bidiSegments(m, l, Math.max(s, l.start), Math.min(e, l.end))) out.push({ page, x: pl.x + seg.x, y: pl.y, w: seg.w, h: l.height });
      return;
    }
    const x1 = xForOffset(m, pl, Math.max(s, l.start));
    const past = e > l.end || (e === l.end && !l.last && id !== to.para) || (l.last && e === Infinity);
    const x2 = e >= l.end ? pl.x + Math.max(l.left, contentEnd(l)) + (past ? 5 : 0) : xForOffset(m, pl, e);
    if (x2 > x1) out.push({ page, x: x1, y: pl.y, w: x2 - x1, h: l.height });
  };
  const part = partOf(doc, from.para);
  if (part !== 'body') {
    const hit = findLine(engine, from, pageHint);
    if (!hit) return out;
    const page = engine.pages[hit.page];
    for (const pl of partLines(page, hit.part as 'header' | 'footer')) emit(hit.page, pl);
    return out;
  }
  const f0 = engine.flatOf(from.para);
  const f1 = engine.flatOf(to.para);
  if (f0 < 0 || f1 < 0) return out;
  const k0 = Math.max(0, engine.pageIndexForFlat(f0));
  for (let i = k0; i < engine.pages.length; i++) {
    const page = engine.pages[i];
    if (page.start.flat > f1) break;
    for (const pl of page.lines) emit(i, pl);
  }
  return out;
}

function contentEnd(l: PlacedLine['line']): number {
  let x = l.left;
  for (const f of l.frags) if (f.kind !== 'break') x = Math.max(x, f.x + f.w);
  return x;
}
