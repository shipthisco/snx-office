/**
 * Caret navigation over the model and the layout: paragraph order (using the document index, never a scan of the
 * whole document), character / word steps, line Home/End and vertical moves that keep a goal x.
 * Everything here is pure: it reads the model and the layout and returns positions.
 */
import type { Block, DocxDocument, Paragraph, Pos } from '../model';
import { getParagraph, paragraphLength, paragraphText } from '../model';
import type { LayoutEngine, PlacedLine } from '../layout';
import { findLine, offsetAtX, partLines, xForOffset } from '../layout';

/** First (dir 1) or last (dir -1) paragraph of a block list, descending into tables and wrappers. */
export function edgeParagraph(blocks: Block[], dir: 1 | -1): Paragraph | undefined {
  const n = blocks.length;
  for (let k = 0; k < n; k++) {
    const b = blocks[dir === 1 ? k : n - 1 - k];
    if (b.type === 'p') return b;
    if (b.type === 'tbl') {
      const rows = b.rows;
      for (let r = 0; r < rows.length; r++) {
        const cells = rows[dir === 1 ? r : rows.length - 1 - r].cells;
        for (let c = 0; c < cells.length; c++) {
          const p = edgeParagraph(cells[dir === 1 ? c : cells.length - 1 - c].blocks, dir);
          if (p) return p;
        }
      }
    } else if (b.type === 'wrap') {
      const p = edgeParagraph(b.blocks, dir);
      if (p) return p;
    }
  }
  return undefined;
}

/**
 * The paragraph after (dir 1) / before (dir -1) `id` in document order, staying inside the same root part (body or
 * one header/footer). Cost: index lookups plus an indexOf in each enclosing container.
 */
export function adjacentPara(doc: DocxDocument, id: string, dir: 1 | -1): Paragraph | undefined {
  const ix = doc.index;
  let blockId = id;
  for (let guard = 0; guard < 64; guard++) {
    const c = ix.parent.get(blockId);
    const b = ix.blocks.get(blockId);
    if (!c || !b) return undefined;
    const i = c.blocks.indexOf(b);
    for (let k = i + dir; k >= 0 && k < c.blocks.length; k += dir) {
      const p = edgeParagraph([c.blocks[k]], dir);
      if (p) return p;
    }
    if (c === doc.body || doc.headerFooters.has(c.id)) return undefined;
    const ce = ix.cells.get(c.id);
    if (ce) {
      const rows = ce.table.rows;
      let r = rows.indexOf(ce.row);
      let k = ce.row.cells.indexOf(ce.cell) + dir;
      while (r >= 0 && r < rows.length) {
        const cells = rows[r].cells;
        for (; k >= 0 && k < cells.length; k += dir) {
          const p = edgeParagraph(cells[k].blocks, dir);
          if (p) return p;
        }
        r += dir;
        if (r >= 0 && r < rows.length) k = dir === 1 ? 0 : rows[r].cells.length - 1;
      }
      blockId = ce.table.id;
      continue;
    }
    const owner = ix.owner.get(c.id);
    if (!owner) return undefined;
    blockId = owner;
  }
  return undefined;
}

/** The root container (body or header/footer part) of a paragraph. */
export function rootBlocks(doc: DocxDocument, paraId: string): Block[] {
  const ix = doc.index;
  let id = paraId;
  for (let guard = 0; guard < 64; guard++) {
    const c = ix.parent.get(id);
    if (!c) break;
    if (c === doc.body || doc.headerFooters.has(c.id)) return c.blocks;
    const owner = ix.owner.get(c.id);
    if (!owner) return c.blocks;
    id = owner;
  }
  return doc.body.blocks;
}

export function docStart(doc: DocxDocument, paraId: string): Pos {
  const p = edgeParagraph(rootBlocks(doc, paraId), 1);
  return { para: p ? p.id : paraId, offset: 0 };
}

export function docEnd(doc: DocxDocument, paraId: string): Pos {
  const p = edgeParagraph(rootBlocks(doc, paraId), -1);
  return p ? { para: p.id, offset: paragraphLength(p) } : { para: paraId, offset: 0 };
}

const isLow = (c: number): boolean => c >= 0xdc00 && c <= 0xdfff;

/** One character left/right, crossing paragraph boundaries; surrogate pairs move as one. */
export function moveChar(doc: DocxDocument, pos: Pos, dir: 1 | -1): Pos {
  const p = getParagraph(doc, pos.para);
  const len = paragraphLength(p);
  if (dir === 1) {
    if (pos.offset < len) {
      const text = paragraphText(p);
      const step = isLow(text.charCodeAt(pos.offset + 1)) ? 2 : 1;
      return { para: p.id, offset: Math.min(len, pos.offset + step) };
    }
    const n = adjacentPara(doc, p.id, 1);
    return n ? { para: n.id, offset: 0 } : pos;
  }
  if (pos.offset > 0) {
    const text = paragraphText(p);
    const step = pos.offset >= 2 && isLow(text.charCodeAt(pos.offset - 1)) ? 2 : 1;
    return { para: p.id, offset: pos.offset - step };
  }
  const prev = adjacentPara(doc, p.id, -1);
  return prev ? { para: prev.id, offset: paragraphLength(prev) } : pos;
}

const WORD_RE = /[\p{L}\p{N}_'’]/u;
export const isWordChar = (ch: string): boolean => WORD_RE.test(ch);
const isSpace = (ch: string): boolean => ch === ' ' || ch === ' ' || ch === '\t';

/** Word-wise step inside a text: to the start of the next word (dir 1) or of the previous one (dir -1). */
export function wordStep(text: string, off: number, dir: 1 | -1): number {
  const n = text.length;
  let i = off;
  if (dir === 1) {
    if (i < n && isWordChar(text[i])) while (i < n && isWordChar(text[i])) i++;
    else if (i < n && !isSpace(text[i])) i++;
    while (i < n && isSpace(text[i])) i++;
    return i;
  }
  while (i > 0 && isSpace(text[i - 1])) i--;
  if (i > 0 && isWordChar(text[i - 1])) while (i > 0 && isWordChar(text[i - 1])) i--;
  else if (i > 0) i--;
  return i;
}

/** Word around an offset (for double-click): [start, end). Spaces select the run of spaces. */
export function wordAt(text: string, off: number): [number, number] {
  const n = text.length;
  if (!n) return [0, 0];
  let i = Math.min(off, n - 1);
  if (off === n || (!isWordChar(text[i]) && off > 0 && isWordChar(text[off - 1]))) i = off - 1;
  const ch = text[i];
  const same = isWordChar(ch) ? isWordChar : isSpace(ch) ? isSpace : (c: string) => c === ch;
  let a = i;
  let b = i + 1;
  while (a > 0 && same(text[a - 1])) a--;
  while (b < n && same(text[b])) b++;
  // Word also takes the trailing spaces of a word.
  if (isWordChar(ch)) while (b < n && text[b] === ' ') b++;
  return [a, b];
}

/** Word-wise move across paragraphs. */
export function moveWord(doc: DocxDocument, pos: Pos, dir: 1 | -1): Pos {
  const p = getParagraph(doc, pos.para);
  const len = paragraphLength(p);
  if ((dir === 1 && pos.offset >= len) || (dir === -1 && pos.offset <= 0)) return moveChar(doc, pos, dir);
  return { para: p.id, offset: wordStep(paragraphText(p), pos.offset, dir) };
}

/** Start / end of the visual line holding `pos`. */
export function lineEdge(engine: LayoutEngine, pos: Pos, edge: 'start' | 'end', pageHint?: number): Pos {
  const hit = findLine(engine, pos, pageHint);
  if (!hit) return pos;
  const l = hit.pl.line;
  if (edge === 'start') return { para: pos.para, offset: l.start };
  if (l.last) return { para: pos.para, offset: l.end };
  // Soft-wrapped or broken line: stay before the trailing space / break so the caret stays on this line.
  const text = paragraphText(getParagraph(engine.doc, pos.para));
  const ch = text[l.end - 1];
  return { para: pos.para, offset: l.brk || ch === ' ' ? Math.max(l.start, l.end - 1) : l.end };
}

export interface VMove {
  pos: Pos;
  page: number;
}

function linesOf(engine: LayoutEngine, page: number, part: 'body' | 'header' | 'footer'): PlacedLine[] {
  const p = engine.pages[page];
  if (!p) return [];
  return part === 'body' ? p.lines : partLines(p, part);
}

function pickVertical(lines: PlacedLine[], cur: PlacedLine | null, top: number, bot: number, goalX: number, dir: 1 | -1): PlacedLine | null {
  let best: PlacedLine | null = null;
  let bestScore = Infinity;
  for (const pl of lines) {
    if (cur && pl.line === cur.line && pl.pl === cur.pl) continue;
    const lt = pl.y;
    const lb = pl.y + pl.line.height;
    let dy: number;
    if (dir === 1) {
      if (lt < bot - 0.5) continue;
      dy = lt - bot;
    } else {
      if (lb > top + 0.5) continue;
      dy = top - lb;
    }
    const dx = goalX < pl.boxL ? pl.boxL - goalX : goalX > pl.boxR ? goalX - pl.boxR : 0;
    const score = dy + dx * 4;
    if (score < bestScore) {
      bestScore = score;
      best = pl;
    }
  }
  return best;
}

/** Up/Down: the position on the visually adjacent line nearest to `goalX` (page px). Crosses pages in the body. */
export function moveVertical(engine: LayoutEngine, pos: Pos, goalX: number, dir: 1 | -1, pageHint?: number): VMove | null {
  const hit = findLine(engine, pos, pageHint);
  if (!hit) return null;
  const cur = hit.pl;
  const m = engine.measurer;
  const lines = linesOf(engine, hit.page, hit.part);
  const curPl = hit.part === 'body' ? cur : (lines.find((l) => l.line === cur.line && l.pl === cur.pl) ?? null);
  const best = pickVertical(lines, curPl, cur.y, cur.y + cur.line.height, goalX, dir);
  if (best) return { pos: { para: best.pl.para.id, offset: offsetAtX(m, best, goalX) }, page: hit.page };
  if (hit.part !== 'body') return null;
  for (let pg = hit.page + dir; pg >= 0; pg += dir) {
    if (dir === 1) engine.ensure(pg + 1);
    if (pg >= engine.pages.length) return null;
    const ls = engine.pages[pg].lines;
    if (!ls.length) continue;
    // Finite sentinels: score by distance from the page edge we enter from (top going down, bottom going up).
    const edge = dir === 1 ? -1e6 : 1e6;
    const b = pickVertical(ls, null, edge, edge, goalX, dir);
    if (b) return { pos: { para: b.pl.para.id, offset: offsetAtX(m, b, goalX) }, page: pg };
  }
  return null;
}

/** Page x of a position (for the goal column). */
export function caretX(engine: LayoutEngine, pos: Pos, pageHint?: number): number | null {
  const hit = findLine(engine, pos, pageHint);
  return hit ? xForOffset(engine.measurer, hit.pl, pos.offset) : null;
}
