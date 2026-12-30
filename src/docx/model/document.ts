/** Document-level helpers: ids, the lookup index, block traversal, sections and header/footer selection. */
import type {
  Block, Container, DocIndex, DocxDocument, HeaderFooter, HeaderFooterType, Paragraph, Section, Table, TableCell, TableRow,
} from './types';
import { withoutDrawn } from './inlines';

let seq = 0;
/** A new id, unique within this JS realm. Prefix by kind: p (paragraph), t (table), r (row), c (cell), w, x. */
export function newId(prefix: string): string {
  return prefix + (++seq).toString(36);
}

export function emptyIndex(): DocIndex {
  return { blocks: new Map(), rows: new Map(), cells: new Map(), parent: new Map(), containers: new Map(), owner: new Map() };
}

/** (Re)build the lookup index for the whole document. O(blocks). */
export function buildIndex(doc: DocxDocument): DocIndex {
  const ix = emptyIndex();
  doc.index = ix;
  registerContainer(ix, doc.body, doc.mainPart);
  for (const hf of doc.headerFooters.values()) registerContainer(ix, hf, hf.id);
  return ix;
}

/** Register a container and everything below it. */
export function registerContainer(ix: DocIndex, c: Container, ownerId: string): void {
  ix.containers.set(c.id, c);
  ix.owner.set(c.id, ownerId);
  registerBlocks(ix, c, c.blocks);
}

export function registerBlocks(ix: DocIndex, c: Container, blocks: Block[]): void {
  for (const b of blocks) {
    ix.blocks.set(b.id, b);
    ix.parent.set(b.id, c);
    if (b.type === 'tbl') registerTable(ix, b);
    else if (b.type === 'wrap') registerContainer(ix, b, b.id);
  }
}

export function registerTable(ix: DocIndex, t: Table): void {
  for (const r of t.rows) registerRow(ix, t, r);
}

export function registerRow(ix: DocIndex, t: Table, r: TableRow): void {
  ix.rows.set(r.id, { row: r, table: t });
  for (const c of r.cells) registerCell(ix, t, r, c);
}

export function registerCell(ix: DocIndex, t: Table, r: TableRow, c: TableCell): void {
  ix.cells.set(c.id, { cell: c, row: r, table: t });
  registerContainer(ix, c, t.id);
}

export function getBlock(doc: DocxDocument, id: string): Block | undefined {
  return doc.index.blocks.get(id);
}

export function getParagraph(doc: DocxDocument, id: string): Paragraph {
  const b = doc.index.blocks.get(id);
  if (!b || b.type !== 'p') throw new Error(`No paragraph ${id}`);
  return b;
}

export function getTable(doc: DocxDocument, id: string): Table {
  const b = doc.index.blocks.get(id);
  if (!b || b.type !== 'tbl') throw new Error(`No table ${id}`);
  return b;
}

export function getContainer(doc: DocxDocument, id: string): Container {
  const c = doc.index.containers.get(id);
  if (!c) throw new Error(`No container ${id}`);
  return c;
}

/** The container holding a block and the block's index in it (-1 if the block is detached). */
export function locate(doc: DocxDocument, blockId: string): { container: Container; index: number } {
  const container = doc.index.parent.get(blockId);
  if (!container) throw new Error(`Block ${blockId} is not in the document`);
  const block = doc.index.blocks.get(blockId);
  return { container, index: block ? container.blocks.indexOf(block) : -1 };
}

/**
 * The root container (body or header/footer part) and top-level index of the block that contains `blockId`
 * (itself, or the table/wrapper it is nested in). Used to find where layout must restart.
 */
export function topLevel(doc: DocxDocument, blockId: string): { root: Container; index: number; blockId: string } {
  let id = blockId;
  for (let guard = 0; guard < 64; guard++) {
    const c = doc.index.parent.get(id);
    if (!c) break;
    const owner = doc.index.owner.get(c.id);
    if (c === doc.body || doc.headerFooters.has(c.id) || owner === undefined) {
      const b = doc.index.blocks.get(id);
      return { root: c, index: b ? c.blocks.indexOf(b) : -1, blockId: id };
    }
    id = owner;
  }
  throw new Error(`Block ${blockId} is not in the document`);
}

/** Every paragraph in a block list, in document order (descending into tables and wrappers). */
export function* paragraphs(blocks: Block[]): Generator<Paragraph> {
  for (const b of blocks) {
    if (b.type === 'p') yield b;
    else if (b.type === 'tbl') {
      for (const r of b.rows) for (const c of r.cells) yield* paragraphs(c.blocks);
    } else if (b.type === 'wrap') yield* paragraphs(b.blocks);
  }
}

/** Blocks as the file holds them: without the paragraphs and changes drawn for a host's marks. */
export function fileBlocks(blocks: Block[]): Block[] {
  return blocks.flatMap((b): Block[] => {
    if (b.type === 'p') return b.drawn ? [] : [{ ...b, inlines: withoutDrawn(b.inlines) }];
    if (b.type === 'wrap') return [{ ...b, blocks: fileBlocks(b.blocks) }];
    if (b.type === 'tbl') return [{ ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: fileBlocks(c.blocks) })) })) }];
    return [b];
  });
}

/** The paragraph before/after `id` in document order within the same root container. */
export function adjacentParagraph(doc: DocxDocument, id: string, dir: 1 | -1): Paragraph | undefined {
  const { root } = topLevel(doc, id);
  let prev: Paragraph | undefined;
  let found = false;
  for (const p of paragraphs(root.blocks)) {
    if (found) return p;
    if (p.id === id) {
      if (dir === -1) return prev;
      found = true;
    }
    prev = p;
  }
  return undefined;
}

// ---------------------------------------------------------------- sections

export interface SectionSpan {
  section: Section;
  /** Top-level body block indexes [start, end] inclusive. */
  start: number;
  end: number;
  /** Id of the paragraph that carries the section (undefined for the final body section). */
  paraId?: string;
}

const sectionCache = new WeakMap<DocxDocument, { v: number; spans: SectionSpan[] }>();

/** Sections of the body in order. Cached until a structural change (doc.listVersion). */
export function sections(doc: DocxDocument): SectionSpan[] {
  const c = sectionCache.get(doc);
  if (c && c.v === doc.listVersion) return c.spans;
  const spans: SectionSpan[] = [];
  const blocks = doc.body.blocks;
  let start = 0;
  for (let i = 0; i < blocks.length; i++) {
    const p = lastSectionParagraph(blocks[i]);
    if (p?.section) {
      spans.push({ section: p.section, start, end: i, paraId: p.id });
      start = i + 1;
    }
  }
  spans.push({ section: doc.finalSection, start, end: blocks.length - 1 });
  sectionCache.set(doc, { v: doc.listVersion, spans });
  return spans;
}

function lastSectionParagraph(b: Block): Paragraph | undefined {
  if (b.type === 'p') return b.section ? b : undefined;
  if (b.type === 'wrap') {
    for (let i = b.blocks.length - 1; i >= 0; i--) {
      const p = lastSectionParagraph(b.blocks[i]);
      if (p) return p;
    }
  }
  return undefined;
}

/**
 * Header or footer part for a page. `type` is chosen by the caller: 'first' for the first page of a section with
 * titlePg, 'even' for even pages when settings.evenAndOddHeaders, else 'default'. References missing in a section
 * are inherited from the previous section. A 'first'/'even' page without its own part shows nothing when the
 * section asked for it — except that inheritance is attempted first.
 */
export function headerFooterFor(
  doc: DocxDocument,
  sectionIndex: number,
  kind: 'header' | 'footer',
  type: HeaderFooterType
): HeaderFooter | undefined {
  const spans = sections(doc);
  for (let i = Math.min(sectionIndex, spans.length - 1); i >= 0; i--) {
    const refs = kind === 'header' ? spans[i].section.headers : spans[i].section.footers;
    const path = refs[type];
    if (path) return doc.headerFooters.get(path);
  }
  return undefined;
}

/** Which header/footer type applies to a page. pageInSection is 0-based; pageNumber is the displayed number. */
export function headerFooterType(doc: DocxDocument, section: Section, pageInSection: number, pageNumber: number): HeaderFooterType {
  if (pageInSection === 0 && section.titlePg) return 'first';
  if (doc.settings.evenAndOddHeaders && pageNumber % 2 === 0) return 'even';
  return 'default';
}

/** Default US Letter section with 1" margins (Word's default for en-US). */
export function defaultSection(): Section {
  return {
    pgSz: { w: 12240, h: 15840 },
    pgMar: { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 720, footer: 720, gutter: 0 },
    cols: { space: 720 },
    headers: {},
    footers: {},
    docGrid: { 'w:linePitch': '360' },
  };
}

/** Effective page geometry in twips with defaults applied. */
export function pageGeometry(s: Section): { width: number; height: number; top: number; right: number; bottom: number; left: number; header: number; footer: number; gutter: number } {
  const sz = s.pgSz ?? { w: 12240, h: 15840 };
  const m = s.pgMar ?? { top: 1440, right: 1440, bottom: 1440, left: 1440 };
  return {
    width: sz.w,
    height: sz.h,
    top: m.top,
    right: m.right,
    bottom: m.bottom,
    left: m.left,
    header: m.header ?? 720,
    footer: m.footer ?? 720,
    gutter: m.gutter ?? 0,
  };
}
