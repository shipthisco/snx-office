/**
 * Caret and selection painting. The caret is one absolutely positioned element in the (zoomed) page layer, moved
 * on caret changes; selection rectangles are an overlay provider computed per rendered page from layout data.
 * Nothing here touches page content DOM, so caret moves and selection drags never re-render text.
 */
import type { DocxDocument, Pos } from '../model';
import type { LayoutEngine, PageLayout, PlacedLine } from '../layout';
import { bidiSegments, partLines, partOf, xForOffset } from '../layout';
import type { OverlayRect } from '../render/view';
import { paragraphsInRange } from '../model';
import type { Sel } from './commands';
import { isCollapsed, selRange } from './commands';

/** Precomputed range data so the per-page provider is O(lines on page). */
export interface SelInfo {
  from: Pos;
  to: Pos;
  ids: Set<string>;
  /** 'body' or a header/footer part path. */
  part: string;
}

export function selInfo(doc: DocxDocument, s: Sel): SelInfo | null {
  if (isCollapsed(s)) return null;
  const [from, to] = selRange(doc, s);
  const ids = new Set<string>();
  for (const p of paragraphsInRange(doc, from, to)) ids.add(p.id);
  return { from, to, ids, part: partOf(doc, from.para) };
}

function lineRect(engine: LayoutEngine, info: SelInfo, pl: PlacedLine): OverlayRect | OverlayRect[] | null {
  const id = pl.pl.para.id;
  if (!info.ids.has(id)) return null;
  const l = pl.line;
  const s = id === info.from.para ? info.from.offset : 0;
  const e = id === info.to.para ? info.to.offset : Infinity;
  if (e < l.start || s > l.end || (s === l.end && !l.last)) return null;
  if (e === l.start && l.start !== l.end) return null;
  const m = engine.measurer;
  if (l.bidi !== undefined) return bidiRects(engine, pl, Math.max(s, l.start), Math.min(e, l.end));
  const x1 = xForOffset(m, pl, Math.max(s, l.start));
  let x2: number;
  if (e >= l.end) {
    let right = l.left;
    for (const f of l.frags) if (f.kind !== 'break') right = Math.max(right, f.x + f.w);
    // Selection running past the paragraph end shows the paragraph mark as a small block.
    const pastMark = l.last && e === Infinity;
    x2 = pl.x + right + (pastMark || (!l.last && e > l.end) ? 5 : 0);
  } else x2 = xForOffset(m, pl, e);
  if (x2 <= x1) return null;
  return { x: x1, y: pl.y, w: x2 - x1, h: l.height, cls: 'snx-docx-sel' };
}

/** A logical range on a bidi line can be visually split: one rectangle per fragment piece. */
function bidiRects(engine: LayoutEngine, pl: PlacedLine, s: number, e: number): OverlayRect[] {
  return bidiSegments(engine.measurer, pl.line, s, e).map((g) => ({ x: pl.x + g.x, y: pl.y, w: g.w, h: pl.line.height, cls: 'snx-docx-sel' }));
}

/** Selection rectangles on one page. */
export function pageSelection(engine: LayoutEngine, info: SelInfo | null, page: PageLayout): OverlayRect[] {
  if (!info) return [];
  const out: OverlayRect[] = [];
  if (info.part === 'body') {
    for (const pl of page.lines) {
      const r = lineRect(engine, info, pl);
      if (Array.isArray(r)) out.push(...r);
      else if (r) out.push(r);
    }
    return out;
  }
  for (const which of ['header', 'footer'] as const) {
    if (page[which]?.part !== info.part) continue;
    for (const pl of partLines(page, which)) {
      const r = lineRect(engine, info, pl);
      if (Array.isArray(r)) out.push(...r);
      else if (r) out.push(r);
    }
  }
  return out;
}

/** The blinking caret element. */
export class CaretView {
  readonly el: HTMLDivElement;
  private flip = false;

  constructor(d: Document) {
    this.el = d.createElement('div');
    this.el.className = 'snx-docx-caret';
    this.el.dataset['testid'] = 'docx-caret';
    this.el.setAttribute('aria-hidden', 'true');
  }

  /** Place at layer coordinates; restarts the blink so the caret is solid while typing. */
  place(x: number, y: number, h: number, color: string | null): void {
    const st = this.el.style;
    st.transform = `translate(${x}px,${y}px)`;
    st.height = h + 'px';
    st.backgroundColor = color ?? '';
    this.flip = !this.flip;
    this.el.classList.toggle('b1', this.flip);
    this.el.classList.toggle('b2', !this.flip);
    this.el.hidden = false;
  }

  hide(): void {
    this.el.hidden = true;
  }
}
