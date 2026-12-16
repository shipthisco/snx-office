/** Reading body content: blocks (paragraphs, tables, wrappers), inlines (runs, links, fields, drawings). */
import type {
  Block, FieldInline, ImageInline, Inline, Paragraph, ParaProps, RawInline, Relationship, RunProps, Section, Table, TableCell, TableRow,
} from '../model/types';
import { newId } from '../model/document';
import { mapBulletChar } from '../model/numbering';
import { resolveTarget } from '../../core/zip';
import { find, kid, kids, rawAttrsOf, rawOf, textOf, type XEl } from './xml-scan';
import { readCellProps, readParaProps, readRowProps, readRunProps, readSection, readTableProps } from './read-props';

export interface ReadCtx {
  src: string;
  /** Part path being read (for relative relationship targets). */
  part: string;
  rels: Map<string, Relationship>;
  /** Interning caches keyed by the raw XML of rPr / pPr: identical formatting shares one object. */
  rCache: Map<string, RunProps>;
  pCache: Map<string, ParaProps>;
  maxDocPr: number;
  /** Footnote / endnote marks assigned so far (references are numbered in reading order). */
  notes?: { f: number; e: number; marks: Map<string, string> };
  /** Mark of the note being read (shown for w:footnoteRef / w:endnoteRef). */
  noteMark?: string;
}

const EMPTY_RUN: RunProps = {};

function romanLower(n: number): string {
  const v = [1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1];
  const r = ['m', 'cm', 'd', 'cd', 'c', 'xc', 'l', 'xl', 'x', 'ix', 'v', 'iv', 'i'];
  let out = '';
  for (let i = 0; i < v.length; i++) while (n >= v[i]) { out += r[i]; n -= v[i]; }
  return out;
}

export function relTarget(ctx: ReadCtx, rId: string | undefined): string | undefined {
  if (!rId) return undefined;
  const rel = ctx.rels.get(rId);
  if (!rel || rel.external) return undefined;
  return resolveTarget(ctx.part, rel.target);
}

// ---------------------------------------------------------------- blocks

/** Read block-level children of a container element. A trailing w:sectPr (body) is returned separately. */
export function readBlocks(ctx: ReadCtx, el: XEl): { blocks: Block[]; sectPr?: XEl } {
  const blocks: Block[] = [];
  let sectPr: XEl | undefined;
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:p':
        blocks.push(readParagraph(ctx, c));
        break;
      case 'w:tbl':
        blocks.push(readTable(ctx, c));
        break;
      case 'w:sectPr':
        sectPr = c;
        break;
      case 'w:sdt': {
        const content = kid(c, 'w:sdtContent');
        if (content && content.o !== content.e) {
          blocks.push({
            type: 'wrap',
            id: newId('w'),
            tag: c.name,
            before: ctx.src.slice(c.s, content.o),
            after: ctx.src.slice(content.c, c.e),
            blocks: readBlocks(ctx, content).blocks,
            rev: 0,
          });
        } else blocks.push(rawBlock(ctx, c));
        break;
      }
      case 'w:customXml':
        if (c.o !== c.e) {
          blocks.push({
            type: 'wrap',
            id: newId('w'),
            tag: c.name,
            before: ctx.src.slice(c.s, c.o),
            after: ctx.src.slice(c.c, c.e),
            blocks: readBlocks(ctx, c).blocks,
            rev: 0,
          });
        } else blocks.push(rawBlock(ctx, c));
        break;
      default:
        blocks.push(rawBlock(ctx, c));
    }
  }
  return { blocks, sectPr };
}

function rawBlock(ctx: ReadCtx, el: XEl): Block {
  return { type: 'raw', id: newId('x'), xml: rawOf(ctx.src, el), rev: 0 };
}

export function sectionTarget(ctx: ReadCtx): (rId: string) => string | undefined {
  return (rId) => relTarget(ctx, rId);
}

export function readParagraph(ctx: ReadCtx, el: XEl): Paragraph {
  const p: Paragraph = { type: 'p', id: newId('p'), props: {}, inlines: [], rev: 0 };
  const attrs = rawAttrsOf(ctx.src, el);
  if (attrs) p.attrs = attrs;
  const pPr = kid(el, 'w:pPr');
  if (pPr) {
    const key = rawOf(ctx.src, pPr);
    const cached = ctx.pCache.get(key);
    if (cached) p.props = cached;
    else {
      const { props, sectPr } = readParaProps(ctx.src, pPr);
      p.props = props;
      if (sectPr) p.section = readSection(ctx.src, sectPr, sectionTarget(ctx));
      else ctx.pCache.set(key, props);
    }
  }
  p.inlines = collapseFields(readInlines(ctx, el));
  return p;
}

function readTable(ctx: ReadCtx, el: XEl): Table {
  const t: Table = { type: 'tbl', id: newId('t'), props: {}, grid: [], rows: [], rev: 0 };
  let lead = '';
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:tblPr':
        t.props = readTableProps(ctx.src, c);
        break;
      case 'w:tblGrid': {
        let extras = '';
        for (const g of kids(c)) {
          if (g.name === 'w:gridCol') t.grid.push(parseInt(g.attrs['w:w'] ?? '0', 10) || 0);
          else extras += rawOf(ctx.src, g);
        }
        if (extras) t.gridExtras = extras;
        break;
      }
      case 'w:tr':
        t.rows.push(withLead(readRow(ctx, c), lead));
        lead = '';
        break;
      case 'w:sdt': {
        const content = kid(c, 'w:sdtContent');
        const rows = content ? kids(content).filter((k) => k.name === 'w:tr') : [];
        if (rows.length === 1 && content) {
          const r = readRow(ctx, rows[0]);
          r.wrap = { before: ctx.src.slice(c.s, rows[0].s), after: ctx.src.slice(rows[0].e, c.e) };
          t.rows.push(withLead(r, lead));
          lead = '';
        } else {
          // multi-row content controls are unwrapped (keeping their rows) so rows stay independently editable
          for (const r of rows) {
            t.rows.push(withLead(readRow(ctx, r), lead));
            lead = '';
          }
        }
        break;
      }
      default:
        lead += rawOf(ctx.src, c);
    }
  }
  if (lead) t.tail = lead;
  return t;
}

function withLead<T extends { lead?: string }>(x: T, lead: string): T {
  if (lead) x.lead = lead;
  return x;
}

function readRow(ctx: ReadCtx, el: XEl): TableRow {
  const r: TableRow = { id: newId('r'), props: {}, cells: [] };
  const attrs = rawAttrsOf(ctx.src, el);
  if (attrs) r.attrs = attrs;
  let lead = '';
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:tblPrEx':
        r.tblPrEx = rawOf(ctx.src, c);
        break;
      case 'w:trPr':
        r.props = readRowProps(ctx.src, c);
        break;
      case 'w:tc':
        r.cells.push(withLead(readCell(ctx, c), lead));
        lead = '';
        break;
      case 'w:sdt': {
        const content = kid(c, 'w:sdtContent');
        const cells = content ? kids(content).filter((k) => k.name === 'w:tc') : [];
        if (cells.length === 1) {
          const cell = readCell(ctx, cells[0]);
          cell.wrap = { before: ctx.src.slice(c.s, cells[0].s), after: ctx.src.slice(cells[0].e, c.e) };
          r.cells.push(withLead(cell, lead));
        } else for (const k of cells) r.cells.push(withLead(readCell(ctx, k), lead));
        lead = '';
        break;
      }
      default:
        lead += rawOf(ctx.src, c);
    }
  }
  if (lead) r.tail = lead;
  return r;
}

function readCell(ctx: ReadCtx, el: XEl): TableCell {
  const tcPr = kid(el, 'w:tcPr');
  const cell: TableCell = { id: newId('c'), props: tcPr ? readCellProps(ctx.src, tcPr) : {}, blocks: [] };
  const content: XEl = { ...el, children: el.children.filter((k) => typeof k === 'string' || k.name !== 'w:tcPr') };
  cell.blocks = readBlocks(ctx, content).blocks;
  return cell;
}

// ---------------------------------------------------------------- inlines

const WRAPPERS = new Set(['w:ins', 'w:del', 'w:moveFrom', 'w:moveTo', 'w:smartTag', 'w:customXml', 'w:dir', 'w:bdo']);

export function readInlines(ctx: ReadCtx, el: XEl): Inline[] {
  const out: Inline[] = [];
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:pPr':
        break;
      case 'w:r':
        readRun(ctx, c, out);
        break;
      case 'w:hyperlink': {
        const rId = c.attrs['r:id'];
        const rel = rId ? ctx.rels.get(rId) : undefined;
        const h: Inline = { type: 'hyperlink', children: collapseFields(readInlines(ctx, c)) };
        if (rId) h.rId = rId;
        if (rel) h.url = rel.target;
        if (c.attrs['w:anchor'] != null) h.anchor = c.attrs['w:anchor'];
        if (c.attrs['w:tooltip'] != null) h.tooltip = c.attrs['w:tooltip'];
        const other = Object.entries(c.attrs).filter(([k]) => k !== 'r:id' && k !== 'w:anchor' && k !== 'w:tooltip');
        if (other.length) h.attrs = other.map(([k, val]) => ` ${k}="${escapeAttr(val)}"`).join('');
        out.push(h);
        break;
      }
      case 'w:fldSimple': {
        const result = readInlines(ctx, c);
        const f: FieldInline = { type: 'field', simple: true, instr: (c.attrs['w:instr'] ?? '').trim(), props: firstProps(result) ?? EMPTY_RUN, result };
        const other = Object.entries(c.attrs).filter(([k]) => k !== 'w:instr');
        if (other.length) f.attrs = other.map(([k, val]) => ` ${k}="${escapeAttr(val)}"`).join('');
        out.push(f);
        break;
      }
      case 'w:bookmarkStart':
        out.push({ type: 'bookmarkStart', id: c.attrs['w:id'] ?? '', name: c.attrs['w:name'] ?? '', xml: rawOf(ctx.src, c) });
        break;
      case 'w:bookmarkEnd':
        out.push({ type: 'bookmarkEnd', id: c.attrs['w:id'] ?? '', xml: rawOf(ctx.src, c) });
        break;
      case 'w:sdt': {
        const content = kid(c, 'w:sdtContent');
        if (content && content.o !== content.e) {
          out.push({
            type: 'wrap',
            tag: c.name,
            before: ctx.src.slice(c.s, content.o),
            after: ctx.src.slice(content.c, c.e),
            children: collapseFields(readInlines(ctx, content)),
          });
        } else out.push({ type: 'raw', xml: rawOf(ctx.src, c) });
        break;
      }
      default:
        if (WRAPPERS.has(c.name) && c.o !== c.e) {
          out.push({
            type: 'wrap',
            tag: c.name,
            before: ctx.src.slice(c.s, c.o),
            after: ctx.src.slice(c.c, c.e),
            children: collapseFields(readInlines(ctx, c)),
          });
        } else out.push({ type: 'raw', xml: rawOf(ctx.src, c) });
    }
  }
  return out;
}

function escapeAttr(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
}

function firstProps(list: Inline[]): RunProps | undefined {
  for (const i of list) {
    if (i.type === 'text' || i.type === 'tab' || i.type === 'break' || i.type === 'image' || i.type === 'field') return i.props;
    if (i.type === 'hyperlink' || i.type === 'wrap') {
      const p = firstProps(i.children);
      if (p) return p;
    }
  }
  return undefined;
}

function runProps(ctx: ReadCtx, r: XEl): RunProps {
  const rPr = kid(r, 'w:rPr');
  if (!rPr) return EMPTY_RUN;
  const key = rawOf(ctx.src, rPr);
  let p = ctx.rCache.get(key);
  if (!p) {
    p = readRunProps(ctx.src, rPr);
    ctx.rCache.set(key, p);
  }
  return p;
}

function readRun(ctx: ReadCtx, r: XEl, out: Inline[]): void {
  const props = runProps(ctx, r);
  const pushText = (text: string): void => {
    if (!text) return;
    const prev = out[out.length - 1];
    if (prev && prev.type === 'text' && prev.props === props) out[out.length - 1] = { ...prev, text: prev.text + text };
    else out.push({ type: 'text', props, text });
  };
  const rawRun = (c: XEl, extra?: Partial<RawInline>): void => {
    out.push({ type: 'raw', xml: rawOf(ctx.src, c), inRun: true, props, ...extra });
  };
  for (const c of kids(r)) {
    switch (c.name) {
      case 'w:rPr':
      case 'w:lastRenderedPageBreak':
        break;
      case 'w:t':
      case 'w:delText': {
        let t = textOf(c);
        if (c.attrs['xml:space'] !== 'preserve') t = t.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
        pushText(t);
        break;
      }
      case 'w:tab':
        out.push({ type: 'tab', props });
        break;
      case 'w:br': {
        const type = c.attrs['w:type'];
        const kind = type === 'page' ? 'page' : type === 'column' ? 'column' : 'line';
        const br: Inline = { type: 'break', props, kind };
        if (c.attrs['w:clear']) br.clear = c.attrs['w:clear'];
        out.push(br);
        break;
      }
      case 'w:cr':
        out.push({ type: 'break', props, kind: 'line' });
        break;
      case 'w:noBreakHyphen':
        rawRun(c, { text: '\u2011' });
        break;
      case 'w:softHyphen':
        rawRun(c, { text: '\u00AD' });
        break;
      case 'w:sym': {
        const code = parseInt(c.attrs['w:char'] ?? '', 16);
        const ch = Number.isFinite(code) ? mapBulletChar(String.fromCharCode(code), c.attrs['w:font']).text : '';
        rawRun(c, ch ? { text: ch } : {});
        break;
      }
      case 'w:ptab':
        rawRun(c, { text: '\t' });
        break;
      case 'w:footnoteRef':
      case 'w:endnoteRef': {
        if (!ctx.noteMark) {
          rawRun(c);
          break;
        }
        const shown: RunProps = props.vertAlign || props.rStyle ? props : { ...props, vertAlign: 'superscript' };
        out.push({ type: 'raw', xml: rawOf(ctx.src, c), inRun: true, props: shown, text: ctx.noteMark });
        break;
      }
      case 'w:footnoteReference':
      case 'w:endnoteReference': {
        const id = c.attrs['w:id'] ?? '';
        const fn = c.name === 'w:footnoteReference';
        if (c.attrs['w:customMarkFollows'] === '1' || c.attrs['w:customMarkFollows'] === 'true') {
          rawRun(c);
          break;
        }
        const seq = (ctx.notes ??= { f: 0, e: 0, marks: new Map() });
        const n = fn ? ++seq.f : ++seq.e;
        const mark = fn ? String(n) : romanLower(n);
        seq.marks.set((fn ? 'f:' : 'e:') + id, mark);
        const shown: RunProps = props.vertAlign || props.rStyle ? props : { ...props, vertAlign: 'superscript' };
        out.push({ type: 'raw', xml: rawOf(ctx.src, c), inRun: true, props: shown, text: mark, note: (fn ? 'f:' : 'e:') + id });
        break;
      }
      case 'w:fldChar': {
        const t = c.attrs['w:fldCharType'];
        rawRun(c, { fld: t === 'begin' ? 'begin' : t === 'separate' ? 'separate' : 'end' });
        break;
      }
      case 'w:instrText':
      case 'w:delInstrText':
        rawRun(c, { fld: 'instr', instr: textOf(c) });
        break;
      case 'w:drawing':
      case 'mc:AlternateContent': {
        const img = readDrawing(ctx, c, props);
        if (img) out.push(img);
        else rawRun(c);
        break;
      }
      default:
        rawRun(c);
    }
  }
}

function readDrawing(ctx: ReadCtx, el: XEl, props: RunProps): ImageInline | null {
  const holder = find(el, 'wp:inline') ?? find(el, 'wp:anchor');
  if (!holder) return null;
  const ext = kid(holder, 'wp:extent');
  const cx = parseInt(ext?.attrs['cx'] ?? '0', 10) || 0;
  const cy = parseInt(ext?.attrs['cy'] ?? '0', 10) || 0;
  const docPr = kid(holder, 'wp:docPr');
  const id = parseInt(docPr?.attrs['id'] ?? '0', 10);
  if (id > ctx.maxDocPr) ctx.maxDocPr = id;
  const blip = find(holder, 'a:blip');
  const rId = blip?.attrs['r:embed'];
  const img: ImageInline = {
    type: 'image',
    props,
    cx,
    cy,
    anchor: holder.name === 'wp:anchor',
    xml: rawOf(ctx.src, el),
    origCx: cx,
    origCy: cy,
  };
  if (rId) {
    img.rId = rId;
    img.origRId = rId;
    const target = relTarget(ctx, rId);
    if (target) img.target = target;
  }
  if (docPr?.attrs['name']) img.name = docPr.attrs['name'];
  if (docPr?.attrs['descr']) img.descr = docPr.attrs['descr'];
  return img;
}

// ---------------------------------------------------------------- fields

/**
 * Collapse complex fields (fldChar begin … separate … end) that open and close within this inline list into
 * FieldInline. Fields spanning paragraphs keep their markers as raw inlines (their results render as normal text).
 */
export function collapseFields(list: Inline[]): Inline[] {
  let has = false;
  for (const i of list) if (i.type === 'raw' && i.fld === 'begin') {
    has = true;
    break;
  }
  if (!has) return list;
  const out: Inline[] = [];
  let i = 0;
  while (i < list.length) {
    const it = list[i];
    if (it.type !== 'raw' || it.fld !== 'begin') {
      out.push(it);
      i++;
      continue;
    }
    let depth = 0;
    let sep = -1;
    let end = -1;
    for (let j = i; j < list.length; j++) {
      const x = list[j];
      if (x.type !== 'raw' || !x.fld) continue;
      if (x.fld === 'begin') depth++;
      else if (x.fld === 'end') {
        depth--;
        if (depth === 0) {
          end = j;
          break;
        }
      } else if (x.fld === 'separate' && depth === 1 && sep < 0) sep = j;
    }
    if (end < 0) {
      out.push(it);
      i++;
      continue;
    }
    const code = list.slice(i + 1, sep >= 0 ? sep : end);
    const result = sep >= 0 ? collapseFields(list.slice(sep + 1, end)) : [];
    let instr = '';
    for (const x of code) if (x.type === 'raw' && x.fld === 'instr') instr += x.instr ?? '';
    const f: FieldInline = {
      type: 'field',
      simple: false,
      instr: instr.trim(),
      props: firstProps(result) ?? it.props ?? EMPTY_RUN,
      result,
      begin: it,
      code,
      end: list[end] as RawInline,
    };
    if (sep >= 0) f.separate = list[sep] as RawInline;
    out.push(f);
    i = end + 1;
  }
  return out;
}

/** Parse a section with the given context (used by the body reader). */
export function readSectionIn(ctx: ReadCtx, el: XEl): Section {
  return readSection(ctx.src, el, sectionTarget(ctx));
}
