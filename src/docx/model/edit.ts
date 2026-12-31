/**
 * High-level editing commands built from primitive ops. Every command applies its ops immediately and returns an
 * EditResult whose `inverse` undoes it (apply with applyOps). Wrap it in the core UndoManager with makeUndoCommand.
 */
import type { UndoCommand } from '../../core/undo';
import type { Block, DocxDocument, HeaderFooter, HeaderFooterType, ImageInline, Inline, ParaProps, Paragraph, Pos, RunProps, Section, TableCell } from './types';
import { applyOp, applyOps, type Change, type Op } from './ops';
import { applyPatch, patchIsNoop, type Patch } from './props';
import { forEachLeaf, mapRunProps, paragraphLength, propsAt, sliceInlines } from './inlines';
import { getParagraph, locate, newId, paragraphs, registerContainer, sections, topLevel } from './document';

export interface EditResult {
  /** Ops that undo this edit, in application order. */
  inverse: Op[];
  changes: Change[];
  /** Suggested caret after the edit. */
  caret?: Pos;
  /** Written as tracked changes; with tracking on, no other edit is kept. */
  tracked?: boolean;
  /** The mark whose drawn change it met; then none of it is kept. */
  met?: string;
}

/** Collects applied ops for one command. */
export class Tx {
  readonly inverse: Op[] = [];
  readonly changes: Change[] = [];
  constructor(readonly doc: DocxDocument) {}
  apply(op: Op): void {
    const r = applyOp(this.doc, op);
    this.inverse.push(r.inverse);
    this.changes.push(r.change);
  }
  done(caret?: Pos): EditResult {
    return { inverse: this.inverse.slice().reverse(), changes: this.changes, caret };
  }
}

/**
 * An UndoCommand for the core UndoManager. `after` runs after undo/redo with the changes (re-layout) and the
 * caret to restore. Toggling works because applying an inverse batch returns the forward batch.
 */
export function makeUndoCommand(
  doc: DocxDocument,
  edit: EditResult,
  after: (changes: Change[], caret: Pos | undefined) => void,
  opts: { label?: string; mergeKey?: string; caretBefore?: Pos } = {}
): UndoCommand {
  let ops = edit.inverse;
  const caretAfter = edit.caret;
  return {
    label: opts.label,
    mergeKey: opts.mergeKey,
    undo() {
      const r = applyOps(doc, ops);
      ops = r.inverse;
      after(r.changes, opts.caretBefore);
    },
    redo() {
      const r = applyOps(doc, ops);
      ops = r.inverse;
      after(r.changes, caretAfter);
    },
  };
}

// ---------------------------------------------------------------- positions

/**
 * Compare positions in document order (same root container). Cost is O(1) for paragraphs in different top-level
 * blocks (index lookups) and O(table) when both are inside the same table.
 */
export function comparePos(doc: DocxDocument, a: Pos, b: Pos): number {
  if (a.para === b.para) return a.offset - b.offset;
  const ta = topLevel(doc, a.para);
  const tb = topLevel(doc, b.para);
  if (ta.root === tb.root && ta.index !== tb.index) return ta.index - tb.index;
  const block = ta.root.blocks[ta.index];
  for (const p of paragraphs(block ? [block] : ta.root.blocks)) {
    if (p.id === a.para) return -1;
    if (p.id === b.para) return 1;
  }
  return 0;
}

export function orderPos(doc: DocxDocument, a: Pos, b: Pos): [Pos, Pos] {
  return comparePos(doc, a, b) <= 0 ? [a, b] : [b, a];
}

/** Paragraphs from `from.para` to `to.para` inclusive, in document order (only the blocks in between are walked). */
export function paragraphsInRange(doc: DocxDocument, from: Pos, to: Pos): Paragraph[] {
  if (from.para === to.para) return [getParagraph(doc, from.para)];
  const ta = topLevel(doc, from.para);
  const tb = topLevel(doc, to.para);
  const blocks = ta.root === tb.root && ta.index >= 0 && tb.index >= ta.index ? ta.root.blocks.slice(ta.index, tb.index + 1) : ta.root.blocks;
  const out: Paragraph[] = [];
  let on = false;
  for (const p of paragraphs(blocks)) {
    if (p.id === from.para) on = true;
    if (on) out.push(p);
    if (p.id === to.para) break;
  }
  return out;
}

// ---------------------------------------------------------------- text

export function insertText(doc: DocxDocument, pos: Pos, text: string, props?: RunProps): EditResult {
  const tx = new Tx(doc);
  tx.apply({ op: 'insertText', para: pos.para, offset: pos.offset, text, props });
  return tx.done({ para: pos.para, offset: pos.offset + text.length });
}

export function insertInlines(doc: DocxDocument, pos: Pos, inlines: Inline[]): EditResult {
  const tx = new Tx(doc);
  tx.apply({ op: 'insertInlines', para: pos.para, offset: pos.offset, inlines });
  let len = 0;
  for (const i of inlines) len += i.type === 'text' ? i.text.length : i.type === 'bookmarkStart' || i.type === 'bookmarkEnd' ? 0 : 1;
  return tx.done({ para: pos.para, offset: pos.offset + len });
}

/** Insert a tab, line break, page break or column break at the caret with the formatting in effect there. */
export function insertBreak(doc: DocxDocument, pos: Pos, kind: 'tab' | 'line' | 'page' | 'column'): EditResult {
  const props = propsAt(getParagraph(doc, pos.para).inlines, pos.offset);
  const inl: Inline = kind === 'tab' ? { type: 'tab', props } : { type: 'break', props, kind };
  return insertInlines(doc, pos, [inl]);
}

/**
 * Delete [from, to). Within one container, paragraphs between are removed and the end paragraphs merged (Word
 * semantics; the merged paragraph keeps the first paragraph's properties). Tables fully inside the range are
 * removed. Across containers (e.g. body text into a table cell) only text is cleared, nothing is merged.
 */
export function deleteRange(doc: DocxDocument, a: Pos, b: Pos): EditResult {
  const [from, to] = orderPos(doc, a, b);
  const tx = new Tx(doc);
  if (from.para === to.para) {
    if (to.offset > from.offset) tx.apply({ op: 'removeRange', para: from.para, from: from.offset, to: to.offset });
    return tx.done(from);
  }
  const first = locate(doc, from.para);
  const last = locate(doc, to.para);
  if (first.container === last.container) {
    const firstLen = paragraphLength(getParagraph(doc, from.para));
    if (firstLen > from.offset) tx.apply({ op: 'removeRange', para: from.para, from: from.offset, to: firstLen });
    if (to.offset > 0) tx.apply({ op: 'removeRange', para: to.para, from: 0, to: to.offset });
    const between = last.index - first.index - 1;
    if (between > 0) tx.apply({ op: 'removeBlocks', container: first.container.id, index: first.index + 1, count: between });
    tx.apply({ op: 'mergeParagraph', para: from.para });
    return tx.done(from);
  }
  // Different containers: clear text in every touched paragraph.
  for (const p of paragraphsInRange(doc, from, to)) {
    const len = paragraphLength(p);
    const s = p.id === from.para ? from.offset : 0;
    const e = p.id === to.para ? to.offset : len;
    if (e > s) tx.apply({ op: 'removeRange', para: p.id, from: s, to: e });
  }
  return tx.done(from);
}

/** The inlines in a range (for copy). Whole paragraphs in between are returned as blocks. */
export function copyRange(doc: DocxDocument, a: Pos, b: Pos): Block[] {
  const [from, to] = orderPos(doc, a, b);
  const out: Block[] = [];
  for (const p of paragraphsInRange(doc, from, to)) {
    const len = paragraphLength(p);
    const s = p.id === from.para ? from.offset : 0;
    const e = p.id === to.para ? to.offset : len;
    out.push({ type: 'p', id: newId('p'), props: p.props, inlines: sliceInlines(p.inlines, s, e), rev: 0 });
  }
  return out;
}

// ---------------------------------------------------------------- paragraphs

/**
 * Split the paragraph at the caret (Enter). The new paragraph copies the properties; when splitting at the end of
 * a paragraph whose style names a different `next` style, the new paragraph uses that style (Heading → Normal).
 */
export function splitParagraph(doc: DocxDocument, pos: Pos, opts: { nextStyle?: string } = {}): EditResult {
  const p = getParagraph(doc, pos.para);
  const tx = new Tx(doc);
  const id = newId('p');
  let newProps: ParaProps | undefined;
  const atEnd = pos.offset >= paragraphLength(p);
  const style = p.props.styleId ? doc.styles.styles.get(p.props.styleId) : undefined;
  const next = opts.nextStyle ?? (atEnd && style?.next && style.next !== style.id ? style.next : undefined);
  if (next) {
    const { numPr: _n, pageBreakBefore: _b, ...rest } = p.props;
    newProps = { ...rest, styleId: next };
  } else if (p.props.pageBreakBefore) {
    const { pageBreakBefore: _b, ...rest } = p.props;
    newProps = rest;
  }
  tx.apply({ op: 'splitParagraph', para: p.id, offset: pos.offset, newId: id, newProps });
  return tx.done({ para: id, offset: 0 });
}

/** Join a paragraph with the next one (Delete at the end / Backspace at the start of the next). */
export function mergeParagraphs(doc: DocxDocument, paraId: string): EditResult {
  const p = getParagraph(doc, paraId);
  const caret = { para: p.id, offset: paragraphLength(p) };
  const tx = new Tx(doc);
  tx.apply({ op: 'mergeParagraph', para: paraId });
  return tx.done(caret);
}

export function setParagraphProps(doc: DocxDocument, paraIds: string[], patch: Patch<ParaProps>): EditResult {
  const tx = new Tx(doc);
  for (const id of paraIds) {
    const p = getParagraph(doc, id);
    if (!patchIsNoop(p.props, patch)) tx.apply({ op: 'setParaProps', para: id, patch });
  }
  return tx.done();
}

/** Apply a paragraph style (clears direct numbering if the style brings its own). */
export function setParagraphStyle(doc: DocxDocument, paraIds: string[], styleId: string): EditResult {
  return setParagraphProps(doc, paraIds, { styleId });
}

// ---------------------------------------------------------------- run formatting

/**
 * Apply a run-props patch over a range (may span paragraphs). A collapsed range does nothing — the editor keeps
 * "pending" formatting for the caret and passes it to insertText instead.
 */
export function applyRunProps(doc: DocxDocument, a: Pos, b: Pos, patch: Patch<RunProps>): EditResult {
  const [from, to] = orderPos(doc, a, b);
  const tx = new Tx(doc);
  const cache = new Map<RunProps, RunProps>();
  const fn = (rp: RunProps): RunProps => {
    let r = cache.get(rp);
    if (!r) {
      r = applyPatch(rp, patch);
      cache.set(rp, r);
    }
    return r;
  };
  for (const p of paragraphsInRange(doc, from, to)) {
    const len = paragraphLength(p);
    const s = p.id === from.para ? from.offset : 0;
    const e = p.id === to.para ? to.offset : len;
    if (e > s) {
      const next = mapRunProps(p.inlines, s, e, fn);
      if (next !== p.inlines) tx.apply({ op: 'setInlines', para: p.id, inlines: next });
    }
    // The paragraph mark is formatted only when it is selected, i.e. the range runs past the paragraph's end (as in
    // Word: Shift+Home over a list item must not resize its number). It drives list labels and empty-line height.
    if (p.id !== to.para) {
      const mark = applyPatch(p.props.rPr, patch);
      if (!patchIsNoop(p.props.rPr, patch)) tx.apply({ op: 'setParaProps', para: p.id, patch: { rPr: mark } });
    }
  }
  return tx.done();
}

/** Remove all direct run formatting in a range (keeps character style unless `keepStyle` is false). */
export function clearRunFormatting(doc: DocxDocument, a: Pos, b: Pos): EditResult {
  const [from, to] = orderPos(doc, a, b);
  const tx = new Tx(doc);
  for (const p of paragraphsInRange(doc, from, to)) {
    const len = paragraphLength(p);
    const s = p.id === from.para ? from.offset : 0;
    const e = p.id === to.para ? to.offset : len;
    if (e > s) tx.apply({ op: 'setInlines', para: p.id, inlines: mapRunProps(p.inlines, s, e, () => ({})) });
  }
  return tx.done();
}

/**
 * Direct run props common to the whole range (a key is present only if every leaf agrees). For a collapsed range,
 * the props in effect at the caret. Used for toolbar state.
 */
export function runPropsInRange(doc: DocxDocument, a: Pos, b: Pos): RunProps {
  const [from, to] = orderPos(doc, a, b);
  if (from.para === to.para && from.offset === to.offset) return propsAt(getParagraph(doc, from.para).inlines, from.offset);
  let common: Record<string, unknown> | null = null;
  for (const p of paragraphsInRange(doc, from, to)) {
    const s = p.id === from.para ? from.offset : 0;
    const e = p.id === to.para ? to.offset : paragraphLength(p);
    forEachLeaf(p.inlines, s, e, (_i, props) => {
      const rp = (props ?? {}) as Record<string, unknown>;
      if (!common) {
        common = { ...rp };
        return;
      }
      for (const k of Object.keys(common)) if (JSON.stringify(common[k]) !== JSON.stringify(rp[k])) delete common[k];
    });
  }
  return (common ?? {}) as RunProps;
}

/** Wrap a range of one paragraph in a hyperlink to `url` (or an internal bookmark `#name`). */
export function insertHyperlink(doc: DocxDocument, pos: Pos, text: string, url: string, props?: RunProps): EditResult {
  const p = getParagraph(doc, pos.para);
  const rp = props ?? { ...propsAt(p.inlines, pos.offset), rStyle: doc.styles.styles.has('Hyperlink') ? 'Hyperlink' : undefined };
  const link: Inline = url.startsWith('#')
    ? { type: 'hyperlink', anchor: url.slice(1), children: [{ type: 'text', props: rp, text }] }
    : { type: 'hyperlink', url, children: [{ type: 'text', props: rp, text }] };
  const tx = new Tx(doc);
  tx.apply({ op: 'insertInlines', para: p.id, offset: pos.offset, inlines: [link] });
  return tx.done({ para: p.id, offset: pos.offset + text.length });
}

// ---------------------------------------------------------------- images

const MIME_EXT: Record<string, string> = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/webp': 'webp' };

/** Register image bytes as a new media part and return its package path. */
export function addMedia(doc: DocxDocument, bytes: Uint8Array, mimeOrExt: string): string {
  const ext = (MIME_EXT[mimeOrExt] ?? mimeOrExt.replace(/^\./, '')).toLowerCase();
  let n = 1;
  const taken = (path: string): boolean => doc.pkg.has(path) || doc.media.has(path);
  while (taken(`word/media/image${n}.${ext}`)) n++;
  const path = `word/media/image${n}.${ext}`;
  doc.media.set(path, bytes);
  return path;
}

/** Insert an inline image (size in EMU) at the caret. */
export function insertImage(
  doc: DocxDocument,
  pos: Pos,
  img: { bytes: Uint8Array; mime: string; cx: number; cy: number; name?: string; descr?: string }
): EditResult {
  const target = addMedia(doc, img.bytes, img.mime);
  const p = getParagraph(doc, pos.para);
  const inline: ImageInline = {
    type: 'image',
    props: propsAt(p.inlines, pos.offset),
    target,
    cx: Math.round(img.cx),
    cy: Math.round(img.cy),
    anchor: false,
    name: img.name ?? target.split('/').pop(),
    descr: img.descr,
  };
  return insertInlines(doc, pos, [inline]);
}

/** Resize an image found at `offset` of a paragraph (EMU). */
export function resizeImage(doc: DocxDocument, pos: Pos, cx: number, cy: number): EditResult {
  const p = getParagraph(doc, pos.para);
  const tx = new Tx(doc);
  let found = false;
  const next = mapImageAt(p.inlines, pos.offset, (img) => {
    found = true;
    return { ...img, cx: Math.round(cx), cy: Math.round(cy) };
  });
  if (found) tx.apply({ op: 'setInlines', para: p.id, inlines: next });
  return tx.done();
}

function mapImageAt(list: Inline[], offset: number, fn: (i: ImageInline) => ImageInline): Inline[] {
  let pos = 0;
  return list.map((it) => {
    const start = pos;
    if (it.type === 'image') {
      pos += 1;
      return start === offset ? fn(it) : it;
    }
    if (it.type === 'hyperlink' || it.type === 'wrap') {
      const len = paragraphLength({ inlines: it.children } as Paragraph);
      pos += len;
      return offset >= start && offset < start + len ? { ...it, children: mapImageAt(it.children, offset - start, fn) } : it;
    }
    pos += paragraphLength({ inlines: [it] } as Paragraph);
    return it;
  });
}

// ---------------------------------------------------------------- blocks

/** A new empty paragraph (optionally with props). */
export function emptyParagraph(props: ParaProps = {}): Paragraph {
  return { type: 'p', id: newId('p'), props, inlines: [], rev: 0 };
}

/**
 * Insert blocks (pasted content) at the caret, Word style: the caret paragraph is split, the first pasted
 * paragraph's content joins the text before the caret, the last pasted paragraph's content joins the text after
 * it, and everything in between is inserted as blocks. Returns the caret after the pasted content.
 */
export function insertBlocksAt(doc: DocxDocument, pos: Pos, blocks: Block[]): EditResult {
  const tx = new Tx(doc);
  if (!blocks.length) return tx.done(pos);
  if (blocks.length === 1 && blocks[0].type === 'p') {
    tx.apply({ op: 'insertInlines', para: pos.para, offset: pos.offset, inlines: blocks[0].inlines });
    return tx.done({ para: pos.para, offset: pos.offset + paragraphLength(blocks[0]) });
  }
  const bId = newId('p');
  tx.apply({ op: 'splitParagraph', para: pos.para, offset: pos.offset, newId: bId });
  let mid = blocks;
  const first = blocks[0];
  const last = blocks[blocks.length - 1];
  if (first.type === 'p') {
    tx.apply({ op: 'insertInlines', para: pos.para, offset: pos.offset, inlines: first.inlines });
    mid = mid.slice(1);
  }
  let tailLen = 0;
  if (last.type === 'p' && mid.length && mid[mid.length - 1] === last) {
    tx.apply({ op: 'insertInlines', para: bId, offset: 0, inlines: last.inlines });
    tailLen = paragraphLength(last);
    mid = mid.slice(0, -1);
  }
  if (mid.length) {
    const { container, index } = locate(doc, pos.para);
    tx.apply({ op: 'insertBlocks', container: container.id, index: index + 1, blocks: mid });
  }
  return tx.done({ para: bId, offset: tailLen });
}

/** New empty cell paragraph list helper used by table commands. */
export function cellWithParagraph(props: TableCell['props'], paraProps: ParaProps = {}): TableCell {
  return { id: newId('c'), props, blocks: [emptyParagraph(paraProps)] };
}

// ---------------------------------------------------------------- sections

/** Change page setup of section `index` (see sections()); e.g. { pgSz, pgMar, titlePg, cols }. */
export function setSectionProps(doc: DocxDocument, index: number, patch: Partial<Section>): EditResult {
  const span = sections(doc)[index];
  const tx = new Tx(doc);
  if (!span) return tx.done();
  const section: Section = { ...span.section, ...patch };
  tx.apply({ op: 'setSection', para: span.paraId ?? null, section });
  return tx.done();
}

/**
 * Give section `index` its own header or footer of the given type (new part with one empty paragraph). The part is
 * registered immediately; the section reference is an undoable op. Returns the caret in the new part.
 */
export function addHeaderFooter(
  doc: DocxDocument,
  kind: 'header' | 'footer',
  index: number,
  type: HeaderFooterType = 'default'
): EditResult & { part: HeaderFooter } {
  let n = 1;
  while (doc.headerFooters.has(`word/${kind}${n}.xml`) || doc.pkg.has(`word/${kind}${n}.xml`)) n++;
  const style = kind === 'header' ? 'Header' : 'Footer';
  const p = emptyParagraph(doc.styles.styles.has(style) ? { styleId: style } : {});
  const part: HeaderFooter = { id: `word/${kind}${n}.xml`, kind, blocks: [p] };
  doc.headerFooters.set(part.id, part);
  registerContainer(doc.index, part, part.id);
  const span = sections(doc)[index];
  const refs = kind === 'header' ? 'headers' : 'footers';
  const patch: Partial<Section> = { [refs]: { ...(span?.section[refs] ?? {}), [type]: part.id } };
  if (type === 'first') patch.titlePg = true;
  const r = setSectionProps(doc, index, patch);
  doc.dirtyParts.add(part.id);
  return { ...r, caret: { para: p.id, offset: 0 }, part };
}
