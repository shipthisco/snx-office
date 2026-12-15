/**
 * Pagination. `layoutPage(start)` lays out exactly one page from a resumable start state and returns the state
 * for the next page, so the engine can lay out pages lazily, in time slices, and restart from any page.
 *
 * Rules implemented: section page size/margins/header/footer distances, header/footer pushing the body,
 * paragraph spacing (Word sums after+before; contextual spacing; space before dropped at the top of a page except
 * on a section's first page or after a hard break), pageBreakBefore, page breaks inside paragraphs, keepNext
 * chains, keepLines, widow/orphan control, section breaks (continuous / new page), table rows that split across
 * pages with repeated header rows, and cantSplit rows.
 */
import type { Block, DocxDocument, Paragraph, SectionSpan, Table } from '../model';
import { headerFooterFor, headerFooterType, pageGeometry } from '../model';
import { BlockLayouter, cutRow, gapBetween, placeParaLines, placeRow, rowRemaining, type Sink } from './flow';
import type { Flow, Line, PageLayout, PageStart, ParaLayout } from './types';
import type { TableLayout } from './table';
import { bandsFor, exclusionOf, placeFloat, type Exclusion, type FloatGeom, type FloatRef } from './floats';

const EPS = 0.01;
/** Space above the footnotes, holding the separator rule, px. */
export const NOTE_SEP = 14;

export interface FlatBody {
  items: (Paragraph | Table)[];
  /** Section index per item. */
  section: number[];
  spans: SectionSpan[];
}

export interface SectionGeom {
  width: number;
  height: number;
  left: number;
  right: number;
  top: number;
  bottom: number;
  header: number;
  footer: number;
  colWidth: number;
}

export function sectionGeom(span: SectionSpan): SectionGeom {
  const g = pageGeometry(span.section);
  const left = (g.left + g.gutter) / 15;
  const right = g.right / 15;
  const width = g.width / 15;
  return {
    width,
    height: g.height / 15,
    left,
    right,
    top: g.top / 15,
    bottom: g.bottom / 15,
    header: g.header / 15,
    footer: g.footer / 15,
    colWidth: Math.max(24, width - left - right),
  };
}

export function flowHasPageFields(f: Flow): boolean {
  for (const pl of f.lines) for (const fr of pl.line.frags) if (fr.pageField) return true;
  return false;
}

export class Paginator {
  private fieldCache = new WeakMap<Flow, boolean>();
  private lineNotes = new WeakMap<Line, string[]>();
  private noteFlows = new Map<string, Flow>();

  /** `seen` records the last layout of each table that pagination placed (the engine diffs edits against it). */
  constructor(private doc: DocxDocument, private blocks: BlockLayouter, private body: FlatBody, private seen?: WeakMap<Table, TableLayout>) {}

  /** The start state of a document's first page. */
  firstStart(): PageStart {
    return this.mkStart(0, 0, null, this.body.section[0] ?? 0, 0, 0, this.startNumber(this.body.section[0] ?? 0, 1), false);
  }

  mkStart(flat: number, line: number, sub: number[] | null, section: number, pageInSection: number, index: number, number: number, hardBreak: boolean): PageStart {
    const block = this.body.items[flat] ?? null;
    const row = block && block.type === 'tbl' ? (block.rows[line] ?? null) : null;
    return { flat, block, blockRev: block ? block.rev : 0, line, row, sub, section, pageInSection, index, number, hardBreak, blank: false };
  }

  private startNumber(section: number, fallback: number): number {
    const v = this.body.spans[section]?.section.pgNumType?.['w:start'];
    const n = v != null ? parseInt(v, 10) : NaN;
    return Number.isFinite(n) ? n : fallback;
  }

  private hasFields(f: Flow): boolean {
    let v = this.fieldCache.get(f);
    if (v === undefined) this.fieldCache.set(f, (v = flowHasPageFields(f)));
    return v;
  }

  layoutPage(s: PageStart): { page: PageLayout; next: PageStart | null } {
    const { doc, blocks, body } = this;
    const span = body.spans[s.section] ?? body.spans[body.spans.length - 1];
    const g = sectionGeom(span);
    const page: PageLayout = {
      index: s.index, number: s.number, section: s.section, pageInSection: s.pageInSection,
      width: g.width, height: g.height, left: g.left, right: g.width - g.right, top: g.top, bottom: g.height - g.bottom,
      lines: [], decor: [], start: s, hasPageFields: false, lastFlat: s.flat,
    };
    // Floating pictures on this page and the areas text keeps out of.
    const fgeom: FloatGeom = { width: g.width, height: g.height, left: g.left, right: g.width - g.right, top: g.top, bottom: g.height - g.bottom, colLeft: g.left, colRight: g.left + g.colWidth };
    const excl: Exclusion[] = [];
    const addFloats = (refs: FloatRef[] | undefined, oy: number): void => {
      if (!refs) return;
      for (const ref of refs) {
        const pf = placeFloat(ref, fgeom, oy + ref.y);
        (page.floats ??= []).push(pf);
        const ex = exclusionOf(pf, ref.spec);
        if (ex) excl.push(ex);
      }
    };
    const hfType = headerFooterType(doc, span.section, s.pageInSection, s.number);
    const hdr = headerFooterFor(doc, s.section, 'header', hfType);
    if (hdr) {
      const flow = blocks.headerFooter(hdr, g.colWidth);
      page.header = { flow, y: g.header, part: hdr.id };
      addFloats(flow.floats, g.header);
      page.top = Math.max(page.top, g.header + flow.height);
      if (this.hasFields(flow)) page.hasPageFields = true;
    }
    const ftr = headerFooterFor(doc, s.section, 'footer', hfType);
    if (ftr) {
      const flow = blocks.headerFooter(ftr, g.colWidth);
      const fy = g.height - g.footer - flow.height;
      page.footer = { flow, y: fy, part: ftr.id };
      addFloats(flow.floats, fy);
      page.bottom = Math.min(page.bottom, fy);
    }
    if (page.footer && this.hasFields(page.footer.flow)) page.hasPageFields = true;

    const sink: Sink = { lines: page.lines, decor: page.decor };
    const top = page.top;
    let bottom = Math.max(page.bottom, top + 24);
    const baseBottom = bottom;
    const fullH = bottom - top;
    // Footnotes referenced by lines on this page, and the height they take at the bottom.
    const notesOn = !!doc.footnotes;
    const notes: string[] = [];
    let notesH = 0;
    let y = top;
    let flat = s.flat;
    let line = s.line;
    let sub = s.sub;
    let prev: ParaLayout | null = null;
    let placedAny = false;
    let hardBreak = s.hardBreak;
    let curSec = s.section;
    let colWidth = g.colWidth;
    let next: PageStart | null = null;
    const left = page.left;
    const nextOnPage = (f: number, l: number, sb: number[] | null, hb: boolean): PageStart =>
      this.mkStart(f, l, sb, curSec, s.pageInSection + 1, s.index + 1, s.number + 1, hb);

    outer: while (flat < body.items.length) {
      const b = body.items[flat];
      const bSec = body.section[flat];
      if (bSec !== curSec) {
        const ns = body.spans[bSec].section;
        if (ns.type === 'continuous' && placedAny) {
          curSec = bSec;
          colWidth = sectionGeom(body.spans[bSec]).colWidth;
        } else if (placedAny || flat !== s.flat) {
          next = this.mkStart(flat, 0, null, bSec, 0, s.index + 1, this.startNumber(bSec, s.number + 1), false);
          break;
        } else {
          curSec = bSec;
        }
      }
      if (b.type === 'p') {
        // A paragraph continued from the previous page keeps the line breaks it got around floats there.
        let pl = s.pl && flat === s.flat && line === s.line ? s.pl : blocks.para(b, colWidth);
        let gap = 0;
        if (line === 0) {
          if (pl.rp.pageBreakBefore && placedAny) {
            next = nextOnPage(flat, 0, null, true);
            break;
          }
          gap = placedAny ? gapBetween(prev, pl) : s.pageInSection === 0 || hardBreak ? pl.spaceBefore : 0;
          if (placedAny && pl.rp.keepNext) {
            const chain = this.chainHeight(flat, colWidth, prev);
            if (chain > bottom - y + EPS && chain <= fullH) {
              next = nextOnPage(flat, 0, null, false);
              break;
            }
          }
          if (placedAny && pl.rp.keepLines && gap + pl.height > bottom - y + EPS && pl.height <= fullH) {
            next = nextOnPage(flat, 0, null, false);
            break;
          }
        }
        const floats0 = page.floats?.length ?? 0;
        const excl0 = excl.length;
        if (line === 0) {
          const ptop = y + gap;
          addFloats(pl.floats, ptop);
          const bands = excl.length ? bandsFor(excl, ptop, left) : null;
          if (bands?.length) pl = blocks.para(b, colWidth, undefined, true, bands);
        }
        const lines = pl.lines;
        let avail = bottom - y - gap;
        let n = 0;
        let h = 0;
        let pageBreak = false;
        const notes0 = notes.length;
        for (let k = line; k < lines.length; k++) {
          let extra = 0;
          const add = notesOn ? this.newNotes(lines[k], notes) : null;
          if (add) extra = this.notesHeight([...notes, ...add], g.colWidth) - notesH;
          if (h + lines[k].height + extra > avail + EPS) break;
          if (add) {
            notes.push(...add);
            notesH += extra;
            avail -= extra;
          }
          h += lines[k].height;
          n++;
          if ((lines[k].brk === 'page' || lines[k].brk === 'column') && k < lines.length - 1) {
            pageBreak = true;
            break;
          }
        }
        const remaining = lines.length - line;
        if (n < remaining && !pageBreak) {
          if (pl.rp.widowControl && lines.length > 1) {
            if (remaining - n === 1 && n > 1) {
              n -= 1;
              if (line === 0 && n < 2) n = 0;
            }
            if (line === 0 && n === 1) n = 0;
          }
          if (n === 0 && !placedAny) n = Math.max(1, Math.min(remaining, countFitting(lines, line, avail)));
          if (n === 0) {
            // Moves to the next page with its floats.
            if (page.floats) page.floats.length = floats0;
            excl.length = excl0;
            next = nextOnPage(flat, line, null, false);
            break;
          }
        }
        if (notesOn && notes.length > notes0) {
          // Widow control may have dropped lines: keep only the notes of the lines actually placed.
          notes.length = notes0;
          for (let k = line; k < line + n; k++) {
            const add = this.newNotes(lines[k], notes);
            if (add) notes.push(...add);
          }
          notesH = notes.length ? this.notesHeight(notes, g.colWidth) : 0;
          bottom = Math.max(top + 24, baseBottom - notesH);
        }
        y += gap;
        y = placeParaLines(pl, line, line + n, left, y, left, left + colWidth, sink);
        placedAny = true;
        hardBreak = false;
        page.lastFlat = flat;
        line += n;
        if (line >= lines.length) {
          prev = pl;
          flat++;
          line = 0;
          continue;
        }
        next = nextOnPage(flat, line, null, pageBreak);
        if (pl.wrapped) next.pl = pl;
        break;
      }
      // Table.
      if (line === 0 && !sub && prev) y += prev.spaceAfter;
      prev = null;
      const tl = blocks.table(b, colWidth);
      this.seen?.set(b, tl);
      const tx = left + tl.x;
      let r = line;
      let headersH = 0;
      if ((r > 0 || sub) && tl.headerRows > 0 && r >= tl.headerRows) {
        for (let k = 0; k < tl.headerRows; k++) headersH += tl.rows[k].height;
        if (headersH < fullH / 2 && headersH <= bottom - y) {
          for (let k = 0; k < tl.headerRows; k++) {
            placeRow(tl.rows[k], tx, y, tl.rows[k].height, sink, false);
            y += tl.rows[k].height;
          }
        } else headersH = 0;
      }
      while (r < tl.rows.length) {
        const rb = tl.rows[r];
        const lastRow = r === tl.rows.length - 1;
        if (rb.height <= 0 && !sub) {
          r++;
          continue;
        }
        const need = rowRemaining(rb, sub);
        const avail = bottom - y;
        const slice = sub ? { from: sub, to: sub.map(() => Infinity) } : undefined;
        if (need <= avail + EPS) {
          placeRow(rb, tx, y, need, sink, lastRow, slice);
          y += need;
          r++;
          sub = null;
          placedAny = true;
          page.lastFlat = flat;
          continue;
        }
        const empty = !placedAny;
        if (!empty && (rb.cantSplit || need <= fullH - headersH + EPS)) {
          next = nextOnPage(flat, r, sub, false);
          break outer;
        }
        if (rb.cantSplit) {
          placeRow(rb, tx, y, need, sink, true, slice);
          y += need;
          r++;
          sub = null;
          placedAny = true;
          page.lastFlat = flat;
          continue;
        }
        const cut = cutRow(rb, sub, avail, empty);
        if (!cut.progressed) {
          next = nextOnPage(flat, r, sub, false);
          break outer;
        }
        placeRow(rb, tx, y, avail, sink, true, cut.slice);
        placedAny = true;
        page.lastFlat = flat;
        if (cut.done) {
          y = bottom;
          r++;
          sub = null;
          if (r < tl.rows.length) {
            next = nextOnPage(flat, r, null, false);
            break outer;
          }
          break;
        }
        next = nextOnPage(flat, r, cut.slice.to, false);
        break outer;
      }
      flat++;
      line = 0;
      sub = null;
    }
    if (notesOn) {
      // Every note referenced on the page (table cells included), in reading order.
      const all: string[] = [];
      for (const pl of page.lines) {
        const add = this.newNotes(pl.line, all);
        if (add) all.push(...add);
      }
      if (all.length) {
        const flow = this.noteFlow(all, g.colWidth);
        page.notes = { flow, y: baseBottom - NOTE_SEP - flow.height };
      }
    }
    if (!page.hasPageFields) {
      for (const pl of page.lines) {
        for (const f of pl.line.frags) if (f.pageField) page.hasPageFields = true;
        if (page.hasPageFields) break;
      }
    }
    return { page, next };
  }

  /** Footnote ids referenced on `line` that are not in `have` yet (null when none). */
  private newNotes(line: Line, have: string[]): string[] | null {
    let ids = this.lineNotes.get(line);
    if (ids === undefined) {
      ids = [];
      for (const f of line.frags) if (f.note?.startsWith('f:') && !ids.includes(f.note)) ids.push(f.note);
      this.lineNotes.set(line, ids);
    }
    if (!ids.length) return null;
    const out = ids.filter((x) => !have.includes(x));
    return out.length ? out : null;
  }

  private noteFlow(ids: string[], width: number): Flow {
    const key = width + '|' + ids.join(',');
    let f = this.noteFlows.get(key);
    if (!f) {
      const blocks: Block[] = [];
      for (const id of ids) blocks.push(...(this.doc.footnotes?.get(id.slice(2)) ?? []));
      f = this.blocks.flow(blocks, width, undefined, false);
      if (this.noteFlows.size > 500) this.noteFlows.clear();
      this.noteFlows.set(key, f);
    }
    return f;
  }

  private notesHeight(ids: string[], width: number): number {
    return NOTE_SEP + this.noteFlow(ids, width).height;
  }

  /** Height of a keepNext chain starting at `flat`: the chain's paragraphs plus the first lines of the next block. */
  private chainHeight(flat: number, width: number, prev: ParaLayout | null): number {
    const { body, blocks } = this;
    let h = 0;
    let p = prev;
    const sec = body.section[flat];
    for (let k = flat; k < body.items.length && k < flat + 30; k++) {
      if (body.section[k] !== sec) break;
      const b = body.items[k];
      if (b.type === 'tbl') {
        const tl = blocks.table(b, width);
        if (p) h += p.spaceAfter;
        h += tl.rows[0]?.height ?? 0;
        break;
      }
      const pl = blocks.para(b, width);
      h += gapBetween(p, pl);
      if (pl.rp.keepNext && k + 1 < body.items.length && k !== flat + 29) {
        h += pl.height;
        p = pl;
        continue;
      }
      const need = pl.rp.widowControl ? Math.min(2, pl.lines.length) : 1;
      for (let i = 0; i < need; i++) h += pl.lines[i].height;
      break;
    }
    return h;
  }
}

function countFitting(lines: ParaLayout['lines'], from: number, avail: number): number {
  let h = 0;
  let n = 0;
  for (let k = from; k < lines.length; k++) {
    if (h + lines[k].height > avail + EPS) break;
    h += lines[k].height;
    n++;
  }
  return n;
}
