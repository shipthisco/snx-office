/**
 * Editing commands at the editor level: they take the current selection and return one combined EditResult
 * (inverse ops + changes + caret) built from the model's edit API. No DOM, no layout.
 */
import type { Change, DocxDocument, EditResult, Op, ParaProps, Paragraph, Pos, RunProps, StyleResolver } from '../model';
import {
  applyPatch, comparePos, deleteRange, ensureList, getParagraph, inlinesLength, insertBreak, insertHyperlink,
  insertText, isBulletList, locate, mergeParagraphs, orderPos, paragraphLength, paragraphText, paragraphsInRange, propsAt,
  setParagraphProps, splitInlines, splitParagraph, withoutDrawn, type Patch,
} from '../model';
import { adjacentPara, docStart, wordStep } from './nav';
import { trackedReplace } from './revisions';

export interface Sel {
  anchor: Pos;
  focus: Pos;
}

export const samePos = (a: Pos, b: Pos): boolean => a.para === b.para && a.offset === b.offset;
export const isCollapsed = (s: Sel): boolean => samePos(s.anchor, s.focus);

/** Ordered [from, to] of a selection. */
export function selRange(doc: DocxDocument, s: Sel): [Pos, Pos] {
  if (s.anchor.para === s.focus.para) return s.anchor.offset <= s.focus.offset ? [s.anchor, s.focus] : [s.focus, s.anchor];
  return orderPos(doc, s.anchor, s.focus);
}

/** Paragraphs touched by the selection (document order). */
export function selParagraphs(doc: DocxDocument, s: Sel): Paragraph[] {
  const [a, b] = selRange(doc, s);
  return paragraphsInRange(doc, a, b);
}

/** Concatenate results applied in order into one (inverse undoes all of them, last first). */
export function combine(...rs: (EditResult | null | undefined)[]): EditResult {
  const inverse: Op[] = [];
  const changes: Change[] = [];
  let caret: Pos | undefined;
  for (let k = rs.length - 1; k >= 0; k--) {
    const r = rs[k];
    if (r) for (const op of r.inverse) inverse.push(op);
  }
  for (const r of rs) {
    if (!r) continue;
    for (const c of r.changes) changes.push(c);
    if (r.caret) caret = r.caret;
  }
  return { inverse, changes, caret, tracked: rs.every((r) => !r || r.tracked || !r.inverse.length), met: rs.find((r) => r?.met)?.met };
}

export const isEmptyResult = (r: EditResult): boolean => r.inverse.length === 0;

/** Delete the selection if it is not collapsed; returns the result and the position where the caret ends up. */
function clearSel(doc: DocxDocument, s: Sel): { r: EditResult | null; pos: Pos } {
  if (isCollapsed(s)) return { r: null, pos: s.focus };
  const [from, to] = selRange(doc, s);
  // ponytail: text is struck paragraph by paragraph and the marks between stay; tracked merges come next.
  const r = doc.trackAs
    ? combine(...paragraphsInRange(doc, from, to).map((p) => replaceRange(doc, p.id, p.id === from.para ? from.offset : 0, p.id === to.para ? to.offset : paragraphLength(p), '')))
    : deleteRange(doc, s.anchor, s.focus);
  return { r, pos: r.caret ?? from };
}

/** Run props new text gets at `pos`: an empty paragraph uses its mark props; `pending` toggles apply on top. */
export function typingProps(doc: DocxDocument, pos: Pos, pending?: Patch<RunProps> | null): RunProps {
  // As the file reads there: words drawn beside the caret lend it no formatting.
  const { para, offset } = filePos(doc, pos);
  const p = getParagraph(doc, para);
  let props: RunProps = p.inlines.length === 0 && p.props.rPr ? p.props.rPr : propsAt(withoutDrawn(p.inlines), offset);
  if (pending && Object.keys(pending).length) props = applyPatch(props, pending);
  return props;
}

export function typeText(doc: DocxDocument, s: Sel, text: string, pending?: Patch<RunProps> | null): EditResult {
  const { r, pos } = clearSel(doc, s);
  if (!text) return combine(r, { inverse: [], changes: [], caret: pos });
  return combine(r, replaceRange(doc, pos.para, pos.offset, pos.offset, text, typingProps(doc, pos, pending)));
}

function isListPara(res: StyleResolver, p: Paragraph): boolean {
  return !!res.paragraph(p.props).numId;
}

/** Remove numbering from paragraphs (direct numPr removed; style numbering overridden with numId 0). */
export function removeNumbering(doc: DocxDocument, res: StyleResolver, paras: Paragraph[]): EditResult {
  const parts: EditResult[] = [];
  for (const p of paras) {
    const styleNum = res.paragraphStyle(res.paragraph(p.props).styleId).pPr.numPr?.numId;
    const patch: Patch<ParaProps> = styleNum ? { numPr: { numId: 0 } } : { numPr: null };
    parts.push(setParagraphProps(doc, [p.id], patch));
  }
  return combine(...parts);
}

/** Backspace. `word` deletes to the previous word start. */
export function deleteBackward(doc: DocxDocument, res: StyleResolver, s: Sel, word = false): EditResult | null {
  if (!isCollapsed(s)) return clearSel(doc, s).r;
  const pos = s.focus;
  const p = getParagraph(doc, pos.para);
  if (pos.offset > 0) {
    const text = paragraphText(p);
    let from = word ? wordStep(text, pos.offset, -1) : pos.offset - 1;
    if (!word && from > 0 && /[\udc00-\udfff]/.test(text[from])) from--;
    // Tracked: the struck text stays, so the caret steps back over it.
    return { ...replaceRange(doc, p.id, from, pos.offset, ''), caret: { para: p.id, offset: from } };
  }
  // At the start of a list item: drop the numbering first (Word behaviour).
  if (isListPara(res, p)) return combine(removeNumbering(doc, res, [p]), { inverse: [], changes: [], caret: pos });
  const { container, index } = locate(doc, p.id);
  const prevBlock = container.blocks[index - 1];
  if (prevBlock && prevBlock.type === 'p') return mergeParagraphs(doc, prevBlock.id);
  // Previous block is a table (or nothing): just move into it.
  const prev = adjacentPara(doc, p.id, -1);
  if (prev && prevBlock) return { inverse: [], changes: [], caret: { para: prev.id, offset: paragraphLength(prev) } };
  return null;
}

/** Delete key. */
export function deleteForward(doc: DocxDocument, s: Sel, word = false): EditResult | null {
  if (!isCollapsed(s)) return clearSel(doc, s).r;
  const pos = s.focus;
  const p = getParagraph(doc, pos.para);
  const len = paragraphLength(p);
  if (pos.offset < len) {
    const text = paragraphText(p);
    let to = word ? wordStep(text, pos.offset, 1) : pos.offset + 1;
    if (!word && to < len && /[\udc00-\udfff]/.test(text[to])) to++;
    return replaceRange(doc, p.id, pos.offset, to, '');
  }
  const { container, index } = locate(doc, p.id);
  const next = container.blocks[index + 1];
  if (next && next.type === 'p') return mergeParagraphs(doc, p.id);
  return null;
}

/** Enter: split; on an empty list item, leave the list instead. */
export function enter(doc: DocxDocument, res: StyleResolver, s: Sel): EditResult {
  // ponytail: tracked, Enter starts a new line inside the paragraph; a tracked paragraph mark if clauses must be split.
  if (doc.trackAs) return typeText(doc, s, '\n');
  const { r, pos } = clearSel(doc, s);
  const p = getParagraph(doc, pos.para);
  if (paragraphLength(p) === 0 && isListPara(res, p)) {
    return combine(r, removeNumbering(doc, res, [p]), { inverse: [], changes: [], caret: pos });
  }
  return combine(r, splitParagraph(doc, pos));
}

export function insertBreakAt(doc: DocxDocument, s: Sel, kind: 'tab' | 'line' | 'page' | 'column'): EditResult {
  if (doc.trackAs && (kind === 'tab' || kind === 'line')) return typeText(doc, s, kind === 'tab' ? '\t' : '\n');
  const { r, pos } = clearSel(doc, s);
  return combine(r, insertBreak(doc, pos, kind));
}

/** Toggle bullets / numbering on the selected paragraphs. */
export function toggleList(doc: DocxDocument, res: StyleResolver, s: Sel, kind: 'bullet' | 'decimal'): EditResult {
  const paras = selParagraphs(doc, s);
  const isKind = (p: Paragraph): boolean => {
    const rp = res.paragraph(p.props);
    return !!rp.numId && isBulletList(doc.numbering, rp.numId, rp.ilvl) === (kind === 'bullet');
  };
  if (paras.every(isKind)) return removeNumbering(doc, res, paras);
  // Continue the list of the paragraph just above when it has the same kind.
  const above = adjacentPara(doc, paras[0].id, -1);
  let numId: number;
  if (above && isKind(above)) numId = res.paragraph(above.props).numId!;
  else numId = ensureList(doc.numbering, kind);
  const parts = paras.map((p) => {
    const ilvl = res.paragraph(p.props).numId ? res.paragraph(p.props).ilvl : 0;
    return setParagraphProps(doc, [p.id], { numPr: { numId, ilvl } });
  });
  return combine(...parts);
}

/** Change the list level of numbered paragraphs by delta; returns null when none is numbered. */
export function changeListLevel(doc: DocxDocument, res: StyleResolver, paras: Paragraph[], delta: number): EditResult | null {
  const parts: EditResult[] = [];
  for (const p of paras) {
    const rp = res.paragraph(p.props);
    if (!rp.numId) continue;
    const ilvl = Math.max(0, Math.min(8, rp.ilvl + delta));
    if (ilvl !== rp.ilvl) parts.push(setParagraphProps(doc, [p.id], { numPr: { numId: rp.numId, ilvl } }));
  }
  return parts.length || paras.some((p) => res.paragraph(p.props).numId) ? combine(...parts) : null;
}

/** Increase / decrease the left indent (list paragraphs change level instead). */
export function indent(doc: DocxDocument, res: StyleResolver, s: Sel, dir: 1 | -1): EditResult {
  const paras = selParagraphs(doc, s);
  const lists = changeListLevel(doc, res, paras, dir);
  if (lists) return lists;
  const parts = paras.map((p) => {
    const rp = res.paragraph(p.props);
    const cur = rp.indLeft;
    const step = 720;
    const left = dir === 1 ? Math.floor(cur / step) * step + step : Math.max(0, Math.ceil(cur / step) * step - step);
    const ind = { ...(p.props.ind ?? {}), left };
    delete ind.start;
    return setParagraphProps(doc, [p.id], { ind });
  });
  return combine(...parts);
}

export function setAlign(doc: DocxDocument, s: Sel, jc: string): EditResult {
  return setParagraphProps(doc, selParagraphs(doc, s).map((p) => p.id), { jc });
}

/** Line spacing as a multiple of single (auto rule). */
export function setLineSpacing(doc: DocxDocument, s: Sel, multiple: number): EditResult {
  return combine(
    ...selParagraphs(doc, s).map((p) =>
      setParagraphProps(doc, [p.id], { spacing: { ...(p.props.spacing ?? {}), line: Math.round(multiple * 240), lineRule: 'auto' } })
    )
  );
}

/** Space before / after in points. */
export function setParaSpacing(doc: DocxDocument, s: Sel, which: 'before' | 'after', pt: number): EditResult {
  return combine(
    ...selParagraphs(doc, s).map((p) => {
      const sp = { ...(p.props.spacing ?? {}), [which]: Math.round(pt * 20) };
      if (which === 'before') delete sp.beforeAutospacing;
      else delete sp.afterAutospacing;
      return setParagraphProps(doc, [p.id], { spacing: sp });
    })
  );
}

/** Replace a range of one paragraph with text, keeping the formatting of the first replaced character. */
export function replaceRange(doc: DocxDocument, para: string, from: number, to: number, text: string, typed?: RunProps): EditResult {
  if (doc.trackAs) return trackedReplace(doc, para, from, to, text, doc.trackAs, typed);
  const props = typed ?? propsAt(getParagraph(doc, para).inlines, Math.min(from + 1, to));
  const d = deleteRange(doc, { para, offset: from }, { para, offset: to });
  if (!text) return d;
  return combine(d, insertText(doc, { para, offset: from }, text, props));
}

/** Insert or wrap a hyperlink. A selection inside one paragraph becomes the link text. */
export function linkCmd(doc: DocxDocument, s: Sel, url: string, text: string): EditResult | null {
  const [from, to] = selRange(doc, s);
  if (from.para !== to.para && !isCollapsed(s)) return null;
  const p = getParagraph(doc, from.para);
  const selected = paragraphText(p).slice(from.offset, to.offset);
  const label = text || selected || url;
  const base = propsAt(p.inlines, Math.min(from.offset + 1, Math.max(to.offset, from.offset)));
  const props: RunProps = doc.styles.styles.has('Hyperlink')
    ? { ...base, rStyle: 'Hyperlink' }
    : { ...base, color: { val: '0563C1' }, u: { val: 'single' } };
  const d = from.offset < to.offset ? deleteRange(doc, from, to) : null;
  return combine(d, insertHyperlink(doc, from, label, url, props));
}

/** Keep `pos` valid after the model changed (clamped to the paragraph; falls back to `fallback`). */
export function clampPos(doc: DocxDocument, pos: Pos): Pos {
  const b = doc.index.blocks.get(pos.para);
  if (!b || b.type !== 'p' || !doc.index.parent.has(pos.para)) return docStart(doc, pos.para);
  return { para: pos.para, offset: Math.max(0, Math.min(pos.offset, paragraphLength(b))) };
}

/** `pos` as the file counts it: without the words drawn before it for a host's marks; in an added paragraph, the end of the one before. */
export function filePos(doc: DocxDocument, pos: Pos): Pos {
  const b = doc.index.blocks.get(pos.para);
  if (b?.type !== 'p') return pos;
  const prev = b.drawn && adjacentPara(doc, b.id, -1);
  if (prev) return filePos(doc, { para: prev.id, offset: paragraphLength(prev) });
  const [left] = splitInlines(b.inlines, pos.offset);
  return { para: pos.para, offset: pos.offset - inlinesLength(left) + inlinesLength(withoutDrawn(left)) };
}

/** Where a position of filePos is now, among the words drawn. */
export function drawnPos(doc: DocxDocument, pos: Pos): Pos {
  const b = doc.index.blocks.get(pos.para);
  let { offset } = pos;
  let end = b?.type === 'p' ? paragraphLength(b) : offset;
  while (offset < end) {
    const mid = Math.ceil((offset + end) / 2);
    if (filePos(doc, { para: pos.para, offset: mid }).offset <= pos.offset) offset = mid;
    else end = mid - 1;
  }
  return clampPos(doc, { para: pos.para, offset });
}

export { comparePos };
