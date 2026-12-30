/**
 * Clipboard: the selected fragment as model blocks (whole tables kept when fully selected), as HTML, plain text and
 * an internal JSON format; and the reverse for paste (internal → HTML → plain text).
 */
import type { Block, DocxDocument, Paragraph, Pos, Table } from '../model';
import { copyRange, getParagraph, locate, newId, paragraphLength, sliceInlines } from '../model';
import { blocksToHtml, blocksToText, htmlToBlocks, textToBlocks } from '../io';
import type { Sel } from './commands';
import { selRange, typingProps } from './commands';

export const INTERNAL_MIME = 'application/x-snx-docx';

/** Deep copy with fresh ids (blocks pasted twice must not share ids). */
export function cloneBlocks(blocks: Block[]): Block[] {
  return blocks.map(cloneBlock);
}

function cloneBlock(b: Block): Block {
  switch (b.type) {
    case 'p':
      return { ...b, id: newId('p'), rev: 0, section: undefined, attrs: undefined };
    case 'tbl':
      return cloneTable(b);
    case 'wrap':
      return { ...b, id: newId('w'), blocks: cloneBlocks(b.blocks), rev: 0 };
    case 'raw':
      return { ...b, id: newId('x'), rev: 0 };
  }
}

function cloneTable(t: Table): Table {
  return {
    ...t,
    id: newId('t'),
    rev: 0,
    rows: t.rows.map((r) => ({ ...r, id: newId('r'), cells: r.cells.map((c) => ({ ...c, id: newId('c'), blocks: cloneBlocks(c.blocks) })) })),
  };
}

/** The selected content as blocks. Same container: partial ends + whole blocks between (tables included). */
export function fragment(doc: DocxDocument, s: Sel): Block[] {
  const [from, to] = selRange(doc, s);
  if (from.para === to.para) {
    const p = getParagraph(doc, from.para);
    return [{ type: 'p', id: newId('p'), props: p.props, inlines: sliceInlines(p.inlines, from.offset, to.offset), rev: 0 }];
  }
  const a = locate(doc, from.para);
  const b = locate(doc, to.para);
  if (a.container !== b.container) return copyRange(doc, from, to);
  const first = getParagraph(doc, from.para);
  const last = getParagraph(doc, to.para);
  const out: Block[] = [
    { type: 'p', id: newId('p'), props: first.props, inlines: sliceInlines(first.inlines, from.offset, paragraphLength(first)), rev: 0 },
  ];
  for (let i = a.index + 1; i < b.index; i++) out.push(cloneBlock(a.container.blocks[i]));
  out.push({ type: 'p', id: newId('p'), props: last.props, inlines: sliceInlines(last.inlines, 0, to.offset), rev: 0 });
  return out;
}

export interface ClipData {
  text: string;
  html: string;
  json: string;
}

export function serialize(doc: DocxDocument, blocks: Block[]): ClipData {
  const html = blocksToHtml(doc, blocks, { images: true });
  const json = JSON.stringify({ v: 1, blocks });
  return {
    text: blocksToText(blocks).replace(/\n$/, ''),
    html: `<meta charset="utf-8"><div data-snx-docx="1">${html}</div>`,
    // Drawn words are no change: without the JSON a paste reads the HTML, where they are text.
    json: /"(drawn|cut)":/.test(json) ? '' : json,
  };
}

/** Blocks to paste from clipboard data, best format first. */
export function parseClipboard(doc: DocxDocument, at: Pos, data: { json?: string; html?: string; text?: string }, plain = false): Block[] {
  if (!plain && data.json) {
    try {
      const o = JSON.parse(data.json) as { v?: number; blocks?: Block[] };
      if (o.v === 1 && Array.isArray(o.blocks)) return cloneBlocks(o.blocks);
    } catch {
      /* fall through */
    }
  }
  if (!plain && data.html && /<[a-z]/i.test(data.html)) {
    const blocks = htmlToBlocks(doc, data.html);
    if (blocks.length) return blocks;
  }
  const text = data.text ?? '';
  if (!text) return [];
  const props = typingProps(doc, at);
  const paras: Paragraph[] = textToBlocks(text, props);
  return paras;
}
