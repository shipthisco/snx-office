/**
 * Paragraph content addressing. A paragraph is a sequence of character offsets 0..length:
 * - text runs count their characters; tab, break, image and field count 1 (atomic);
 * - bookmarks and hidden raw XML count 0; raw with a visible `text` stand-in counts its length;
 * - hyperlinks and wrappers (ins/del/sdt...) count their children.
 * All functions here are pure: they return new arrays/objects and never mutate their input.
 */
import type { Inline, Paragraph, RunProps, TextRun } from './types';
import { deepEqual } from './props';

export const OBJECT_CHAR = '￼';
const EMPTY_PROPS: RunProps = {};

export function inlineLength(i: Inline): number {
  switch (i.type) {
    case 'text':
      return i.text.length;
    case 'tab':
    case 'break':
    case 'image':
    case 'field':
      return 1;
    case 'bookmarkStart':
    case 'bookmarkEnd':
      return 0;
    case 'raw':
      return i.text ? i.text.length : 0;
    case 'hyperlink':
    case 'wrap':
      return inlinesLength(i.children);
  }
}

export function inlinesLength(list: Inline[]): number {
  let n = 0;
  for (const i of list) n += inlineLength(i);
  return n;
}

export function paragraphLength(p: Paragraph): number {
  return inlinesLength(p.inlines);
}

/**
 * Text with exactly one UTF-16 unit per offset: tabs '\t', line breaks '\n', page breaks '\f', column breaks '\v',
 * images/fields U+FFFC. Use for find, word boundaries and caret maths.
 */
export function paragraphText(p: Paragraph | Inline[]): string {
  const list = Array.isArray(p) ? p : p.inlines;
  let s = '';
  for (const i of list) s += inlineText(i);
  return s;
}

function inlineText(i: Inline): string {
  switch (i.type) {
    case 'text':
      return i.text;
    case 'tab':
      return '\t';
    case 'break':
      return i.kind === 'page' ? '\f' : i.kind === 'column' ? '\v' : '\n';
    case 'image':
    case 'field':
      return OBJECT_CHAR;
    case 'raw':
      return i.text ?? '';
    case 'hyperlink':
    case 'wrap':
      return paragraphText(i.children);
    default:
      return '';
  }
}

/** Human-readable text (field results expanded, objects dropped, deleted revisions skipped) for export/word count. */
export function plainText(list: Inline[]): string {
  let s = '';
  for (const i of list) {
    if (i.type === 'text') s += i.text;
    else if (i.type === 'tab') s += '\t';
    else if (i.type === 'break') s += '\n';
    else if (i.type === 'field') s += plainText(i.result);
    else if (i.type === 'raw' && i.text) s += i.text;
    else if (i.type === 'hyperlink') s += plainText(i.children);
    else if (i.type === 'wrap' && i.tag !== 'w:del' && i.tag !== 'w:moveFrom') s += plainText(i.children);
  }
  return s;
}

function withChildren<T extends Inline & { children: Inline[] }>(c: T, children: Inline[]): T {
  return { ...c, children };
}

/**
 * Split at `offset`. Zero-length inlines exactly at the offset go right, except bookmarkEnd which goes left.
 * Containers straddling the offset are split into two containers with the same attributes; with `drawn` the second is marked as cut.
 */
export function splitInlines(list: Inline[], offset: number, drawn?: string): [Inline[], Inline[]] {
  const left: Inline[] = [];
  const right: Inline[] = [];
  let pos = 0;
  let i = 0;
  for (; i < list.length; i++) {
    const it = list[i];
    const len = inlineLength(it);
    if (pos + len < offset || (pos + len === offset && (len > 0 || it.type === 'bookmarkEnd'))) {
      left.push(it);
      pos += len;
      continue;
    }
    if (pos >= offset) break;
    // offset lies strictly inside `it`
    const at = offset - pos;
    if (it.type === 'text') {
      left.push({ ...it, text: it.text.slice(0, at) });
      right.push({ ...it, text: it.text.slice(at) });
    } else if (it.type === 'raw') {
      left.push(it); // raw stand-ins are atomic: keep whole on the left
    } else if (it.type === 'hyperlink' || it.type === 'wrap') {
      const [a, b] = splitInlines(it.children, at, drawn);
      left.push(withChildren(it, a));
      right.push(drawn ? { ...it, children: b, cut: true } : withChildren(it, b));
    } else {
      left.push(it);
    }
    i++;
    break;
  }
  for (; i < list.length; i++) right.push(list[i]);
  return [left, right];
}

export function sliceInlines(list: Inline[], from: number, to: number): Inline[] {
  return splitInlines(splitInlines(list, to)[0], from)[1];
}

/** Remove [from, to). */
export function removeRange(list: Inline[], from: number, to: number): Inline[] {
  const [head, rest] = splitInlines(list, from);
  const [mid, tail] = splitInlines(rest, to - from);
  // Keep zero-length bookmarks/raw that sat inside the removed range? Word deletes them with the text; we do too
  // except bookmarkEnd/Start pairs we cannot safely orphan — keep bookmarks so ids stay paired.
  const keep = mid.filter((i) => i.type === 'bookmarkStart' || i.type === 'bookmarkEnd');
  return normalizeInlines([...head, ...keep, ...tail]);
}

export function insertInlinesAt(list: Inline[], offset: number, items: Inline[]): Inline[] {
  if (!items.length) return list;
  const [a, b] = splitInlines(list, offset);
  return normalizeInlines([...a, ...items, ...b]);
}

/**
 * Insert plain text. Without `props`, the text takes the formatting in effect at the offset (see propsAt).
 * Fast path: extends the text run under the caret in place of a full split/normalise.
 */
export function insertTextAt(list: Inline[], offset: number, text: string, props?: RunProps): Inline[] {
  if (!text) return list;
  const eff = props ?? propsAt(list, offset);
  let pos = 0;
  for (let i = 0; i < list.length; i++) {
    const it = list[i];
    const len = inlineLength(it);
    const end = pos + len;
    // Runs are visited left to right, so a run ending at the offset is preferred over one starting there.
    if (it.type === 'text' && pos <= offset && offset <= end && sameProps(it.props, eff)) {
      const at = offset - pos;
      const copy = list.slice();
      copy[i] = { ...it, text: it.text.slice(0, at) + text + it.text.slice(at) };
      return copy;
    }
    if ((it.type === 'hyperlink' || it.type === 'wrap') && pos < offset && offset < end) {
      const copy = list.slice();
      copy[i] = withChildren(it, insertTextAt(it.children, offset - pos, text, eff));
      return copy;
    }
    if (end > offset) break;
    pos = end;
  }
  const run: TextRun = { type: 'text', props: eff, text };
  return insertInlinesAt(list, offset, [run]);
}

function sameProps(a: RunProps, b: RunProps): boolean {
  return a === b || deepEqual(a, b);
}

/**
 * Run properties for text typed at `offset`: the props of the content just before it (Word behaviour), or the
 * content after it at the start of a paragraph. Hyperlink formatting is not extended past the link end.
 */
export function propsAt(list: Inline[], offset: number): RunProps {
  let pos = 0;
  let before: RunProps | undefined;
  for (const it of list) {
    const len = inlineLength(it);
    const end = pos + len;
    if (len > 0 && pos < offset && offset <= end) {
      if ((it.type === 'hyperlink' || it.type === 'wrap') && (offset < end || it.type === 'wrap')) return propsAt(it.children, offset - pos);
      if (it.type !== 'hyperlink') before = leafProps(it);
      if (offset === end) {
        pos = end;
        continue;
      }
      return before ?? EMPTY_PROPS;
    }
    if (len > 0 && pos >= offset) return before ?? firstProps(it) ?? EMPTY_PROPS;
    pos = end;
  }
  return before ?? EMPTY_PROPS;
}

function leafProps(i: Inline): RunProps | undefined {
  switch (i.type) {
    case 'text':
    case 'tab':
    case 'break':
    case 'image':
    case 'field':
      return i.props;
    case 'raw':
      return i.props;
    case 'hyperlink':
    case 'wrap':
      return lastProps(i.children);
    default:
      return undefined;
  }
}

function firstProps(i: Inline): RunProps | undefined {
  if (i.type === 'hyperlink') return undefined;
  if (i.type === 'wrap') for (const c of i.children) {
    const p = firstProps(c);
    if (p) return p;
  }
  return leafProps(i);
}

function lastProps(list: Inline[]): RunProps | undefined {
  for (let k = list.length - 1; k >= 0; k--) {
    const p = leafProps(list[k]);
    if (p) return p;
  }
  return undefined;
}

/**
 * The content without the changes drawn for a host's marks: what the file holds, or with `drop` 'w:del' what one reads.
 * The same array when none is drawn.
 */
export function withoutDrawn(list: Inline[], drop: 'w:ins' | 'w:del' = 'w:ins'): Inline[] {
  const out: Inline[] = [];
  const flat = drop === 'w:del' ? list.flatMap((i) => (i.type === 'wrap' && i.tag === '' ? i.children : i)) : list;
  // Join cut halves first: with a struck one left out, the other would join the link before it.
  for (const i of arraysSame(flat, list) ? list : normalizeInlines(flat)) {
    if (i.type === 'wrap' && i.drawn) {
      if (i.tag !== drop) out.push(...withoutDrawn(i.children, drop));
    } else if (i.type === 'hyperlink' || i.type === 'wrap') {
      const children = withoutDrawn(i.children, drop);
      // Someone's insertion or a link whose words are all struck: nothing of it is read.
      if (drop === 'w:del' && i.children.length && !children.length) continue;
      out.push(children === i.children ? i : withChildren(i, children));
    } else out.push(i);
  }
  return arraysSame(out, list) ? list : normalizeInlines(out);
}

/** Each drawn change's mark id and the offsets it covers: its whole quote with the new words, or its added paragraph's text. */
export function drawnRanges(list: Inline[], pos = 0, out: [string, [number, number]][] = []): [string, [number, number]][] {
  for (const i of list) {
    const end = pos + inlineLength(i);
    if (i.type === 'wrap' && i.drawn) out.push([i.drawn, [pos, end]]);
    else if (i.type === 'hyperlink' || i.type === 'wrap') drawnRanges(i.children, pos, out);
    pos = end;
  }
  return out;
}

/** Merge adjacent text runs with equal props, and what drawing cut in two, and drop empty text runs (recursively). */
export function normalizeInlines(list: Inline[]): Inline[] {
  const out: Inline[] = [];
  for (const it0 of list) {
    let it = it0;
    if (it.type === 'text' && it.text === '') continue;
    if ((it.type === 'hyperlink' || it.type === 'wrap') && it.children.length) {
      const ch = normalizeInlines(it.children);
      if (ch !== it.children && !arraysSame(ch, it.children)) it = withChildren(it, ch);
    }
    const prev = out[out.length - 1];
    if (it.type === 'text' && prev && prev.type === 'text' && sameProps(prev.props, it.props)) {
      out[out.length - 1] = { ...prev, text: prev.text + it.text };
      continue;
    }
    if (prev && 'children' in prev && 'children' in it && it.cut && deepEqual({ ...prev, children: [], cut: true }, withChildren(it, []))) {
      out[out.length - 1] = withChildren(prev, normalizeInlines([...prev.children, ...it.children]));
      continue;
    }
    out.push(it);
  }
  return arraysSame(out, list) ? list : out;
}

function arraysSame(a: Inline[], b: Inline[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

/**
 * Replace the run props of every leaf in [from, to) with fn(props). Splits runs at the boundaries and merges
 * equal neighbours afterwards. Fields and their results are formatted as a whole.
 */
export function mapRunProps(list: Inline[], from: number, to: number, fn: (p: RunProps) => RunProps): Inline[] {
  if (to <= from) return list;
  const [head, rest] = splitInlines(list, from);
  const [mid, tail] = splitInlines(rest, to - from);
  return normalizeInlines([...head, ...mid.map((i) => mapLeaf(i, fn)), ...tail]);
}

function mapLeaf(i: Inline, fn: (p: RunProps) => RunProps): Inline {
  switch (i.type) {
    case 'text':
    case 'tab':
    case 'break':
    case 'image':
      return { ...i, props: fn(i.props) };
    case 'field':
      return { ...i, props: fn(i.props), result: i.result.map((r) => mapLeaf(r, fn)) };
    case 'hyperlink':
    case 'wrap':
      return withChildren(i, i.children.map((c) => mapLeaf(c, fn)));
    case 'raw':
      return i.props && i.text ? { ...i, props: fn(i.props) } : i;
    default:
      return i;
  }
}

/** Visit leaves overlapping [from, to) with their props (for toolbar state). */
export function forEachLeaf(list: Inline[], from: number, to: number, fn: (i: Inline, props: RunProps | undefined) => void): void {
  let pos = 0;
  for (const it of list) {
    const len = inlineLength(it);
    const end = pos + len;
    const overlaps = from === to ? pos <= from && from <= end && len > 0 : pos < to && end > from;
    if (overlaps) {
      if (it.type === 'hyperlink' || it.type === 'wrap') forEachLeaf(it.children, Math.max(0, from - pos), Math.min(len, to - pos), fn);
      else fn(it, leafProps(it));
    }
    pos = end;
    if (pos > to) break;
  }
}

/** The leaf inline covering character `offset` (the character after the caret), with its start offset. */
export function leafAt(list: Inline[], offset: number): { inline: Inline; start: number; path: Inline[] } | null {
  let pos = 0;
  for (const it of list) {
    const len = inlineLength(it);
    if (len > 0 && offset >= pos && offset < pos + len) {
      if (it.type === 'hyperlink' || it.type === 'wrap') {
        const r = leafAt(it.children, offset - pos);
        return r ? { inline: r.inline, start: r.start + pos, path: [it, ...r.path] } : null;
      }
      return { inline: it, start: pos, path: [] };
    }
    pos += len;
  }
  return null;
}
