/**
 * Tracked changes and comment anchors (model side, no UI).
 *
 * - countRevisions / acceptAll / rejectAll: inserted and deleted runs (w:ins, w:del, w:moveTo, w:moveFrom),
 *   run and paragraph formatting changes (w:rPrChange, w:pPrChange) and paragraph-mark insertions/deletions.
 *   Every change is an undoable op (setInlines / setParaProps / mergeParagraph), so accept/reject all is one
 *   undo step.
 * - commentRanges: where each comment's range starts and ends, from the comment markers kept as raw inlines.
 */
import type { Block, DocxDocument, Inline, ParaProps, Paragraph, Pos, RawChild, RunProps } from '../model';
import { OBJECT_CHAR, Tx, deepEqual, drawnRanges, getParagraph, inlineLength, inlinesLength, locate, normalizeInlines, paragraphText, paragraphs, propsAt, splitInlines, withoutDrawn, type EditResult, type Patch } from '../model';
import { escapeXml } from '../../core/xml';
import { revisionAuthor, scanXml, type XEl } from '../io/xml-scan';
import { readParaProps, readRunProps } from '../io/read-props';
import { textToBlocks } from '../io/html-import';
import { foldMarks } from '../render/find';

const INS = new Set(['w:ins', 'w:moveTo']);
const DEL = new Set(['w:del', 'w:moveFrom']);

type Mode = 'accept' | 'reject';

function changeChild(extras: RawChild[] | undefined, name: string): RawChild | undefined {
  return extras?.find((x) => x.name === name);
}

export function withoutExtra<T extends { extras?: RawChild[] }>(p: T, name: string): T {
  const rest = (p.extras ?? []).filter((x) => x.name !== name);
  const out = { ...p };
  if (rest.length) out.extras = rest;
  else delete out.extras;
  return out;
}

/** The formatting recorded inside a w:rPrChange / w:pPrChange (the "before" state). */
function innerProps(xml: string, inner: 'w:rPr' | 'w:pPr'): XEl | null {
  try {
    const root = scanXml(xml);
    for (const k of root.children) if (typeof k !== 'string' && k.name === inner) return k;
  } catch {
    /* malformed change record */
  }
  return null;
}

function runProps(p: RunProps, mode: Mode): RunProps {
  const ch = changeChild(p.extras, 'w:rPrChange');
  if (!ch) return p;
  if (mode === 'accept') return withoutExtra(p, 'w:rPrChange');
  const el = innerProps(ch.xml, 'w:rPr');
  return el ? readRunProps(ch.xml, el) : withoutExtra(p, 'w:rPrChange');
}

function transform(list: Inline[], mode: Mode): Inline[] | null {
  let changed = false;
  const out: Inline[] = [];
  for (const i of list) {
    if (i.type === 'wrap' && (INS.has(i.tag) || DEL.has(i.tag))) {
      changed = true;
      const keep = INS.has(i.tag) ? mode === 'accept' : mode === 'reject';
      if (keep) out.push(...(transform(i.children, mode) ?? i.children));
      continue;
    }
    if (i.type === 'hyperlink' || i.type === 'wrap') {
      const c = transform(i.children, mode);
      if (c) {
        changed = true;
        out.push({ ...i, children: c });
      } else out.push(i);
      continue;
    }
    if ((i.type === 'text' || i.type === 'tab' || i.type === 'break' || i.type === 'image' || i.type === 'raw') && i.props && changeChild(i.props.extras, 'w:rPrChange')) {
      changed = true;
      out.push({ ...i, props: runProps(i.props, mode) });
      continue;
    }
    out.push(i);
  }
  return changed ? out : null;
}

function countIn(list: Inline[]): number {
  let n = 0;
  for (const i of list) {
    if (i.type === 'wrap' && (INS.has(i.tag) || DEL.has(i.tag))) n++;
    else if ((i.type === 'text' || i.type === 'tab' || i.type === 'break' || i.type === 'image' || i.type === 'raw') && i.props && changeChild(i.props.extras, 'w:rPrChange')) n++;
    if (i.type === 'hyperlink' || i.type === 'wrap') n += countIn(i.children);
  }
  return n;
}

function markRev(p: Paragraph): 'ins' | 'del' | null {
  const ex = p.props.rPr?.extras;
  if (changeChild(ex, 'w:del')) return 'del';
  if (changeChild(ex, 'w:ins')) return 'ins';
  return null;
}

function* allParagraphs(doc: DocxDocument): Generator<Paragraph> {
  yield* paragraphs(doc.body.blocks);
  for (const hf of doc.headerFooters.values()) yield* paragraphs(hf.blocks);
}

/** Number of tracked changes (each inserted/deleted run group, formatting change or paragraph mark counts 1). */
export function countRevisions(doc: DocxDocument): number {
  let n = 0;
  for (const p of allParagraphs(doc)) {
    n += countIn(withoutDrawn(p.inlines));
    if (changeChild(p.props.extras, 'w:pPrChange')) n++;
    if (markRev(p)) n++;
  }
  return n;
}

function paraPatch(p: Paragraph, mode: Mode): Patch<ParaProps> | null {
  let props = p.props;
  let changed = false;
  const pch = changeChild(props.extras, 'w:pPrChange');
  if (pch) {
    changed = true;
    const el = mode === 'reject' ? innerProps(pch.xml, 'w:pPr') : null;
    if (el) {
      const old = readParaProps(pch.xml, el).props;
      props = { ...old, ...(props.rPr ? { rPr: props.rPr } : {}) };
    } else props = withoutExtra(props, 'w:pPrChange');
  }
  const rev = markRev(p);
  if (rev && props.rPr) {
    changed = true;
    let r = withoutExtra(props.rPr, rev === 'ins' ? 'w:ins' : 'w:del');
    r = runProps(r, mode);
    props = { ...props, rPr: r };
    if (!Object.keys(r).length) delete props.rPr;
  } else if (props.rPr && changeChild(props.rPr.extras, 'w:rPrChange')) {
    changed = true;
    props = { ...props, rPr: runProps(props.rPr, mode) };
  }
  if (!changed) return null;
  const patch: Patch<ParaProps> = {};
  const keys = new Set([...Object.keys(p.props), ...Object.keys(props)]) as Set<keyof ParaProps>;
  for (const k of keys) (patch as Record<string, unknown>)[k] = k in props ? props[k] : null;
  return patch;
}

/** Accept or reject every tracked change in the body and headers/footers, as one undoable edit. */
export function resolveAllRevisions(doc: DocxDocument, mode: Mode): EditResult {
  const tx = new Tx(doc);
  const merges: string[] = [];
  for (const p of [...allParagraphs(doc)]) {
    const inl = transform(p.inlines, mode);
    if (inl) tx.apply({ op: 'setInlines', para: p.id, inlines: inl });
    const rev = markRev(p);
    // A deleted paragraph mark (accepted) or an inserted one (rejected) joins the paragraph with the next one.
    if (rev && (rev === 'del') === (mode === 'accept')) merges.push(p.id);
    const patch = paraPatch(p, mode);
    if (patch) tx.apply({ op: 'setParaProps', para: p.id, patch });
  }
  let caret: Pos | undefined;
  for (let k = merges.length - 1; k >= 0; k--) {
    const id = merges[k];
    if (!doc.index.blocks.has(id)) continue;
    const { container, index } = locate(doc, id);
    const next: Block | undefined = container.blocks[index + 1];
    if (next?.type !== 'p') continue;
    tx.apply({ op: 'mergeParagraph', para: id });
    caret = { para: getParagraph(doc, id).id, offset: 0 };
  }
  return { ...tx.done(caret), tracked: true };
}

/**
 * What to strike in `was`, and the words to write after each strike, so that it reads `now`: only the words that differ,
 * the longest run in common kept first, then the same on either side of it. A lone short word between two changes goes
 * with them. The whole of `was` when less than half of it is kept.
 */
export function changedWords(was: string, now: string): [from: number, to: number, words: string][] {
  const [old, fresh] = [was, now].map((s) => s.match(/\S+|\s+/g) ?? []);
  // A capital or an accent is a difference.
  const [a, b] = [old, fresh].map((side) => side.map((word) => foldMarks(word.normalize('NFKC')).trim()));
  const out: [number, number, string][] = [];
  // `most`: no run inside a stretch is longer than the one found around it, so the search ends there.
  const compare = (i0: number, i1: number, j0: number, j1: number, most: number): void => {
    let [i, j, n] = [0, 0, 0];
    let runs = new Uint16Array(b.length);
    for (let x = i0; x < i1 && n < most; x++) {
      const next = new Uint16Array(b.length);
      for (let y = j0; y < j1; y++) {
        if (a[x] !== b[y]) continue;
        const run = (next[y] = (runs[y - 1] ?? 0) + 1);
        // A lone space is nothing in common: new words keep the one they bring.
        if (run > n && (run > 1 || a[x])) [i, j, n] = [x - run + 1, y - run + 1, run];
      }
      runs = next;
    }
    if (n) {
      compare(i0, i, j0, j, n);
      compare(i + n, i1, j + n, j1, n);
    } else if (i1 > i0 || j1 > j0) {
      const [at, to] = [i0, i1].map((k) => old.slice(0, k).join('').length);
      const words = fresh.slice(j0, j1).join('');
      const prev = out[out.length - 1];
      const between = prev && was.slice(prev[1], at);
      if (prev && between.trim().length < 4) out[out.length - 1] = [prev[0], to, prev[2] + between + words];
      else out.push([at, to, words]);
    }
  };
  compare(0, a.length, 0, b.length, a.length);
  return out.reduce((sum, [from, to]) => sum + to - from, 0) * 2 > was.length ? [[0, was.length, now]] : out;
}

/**
 * Strike [from, to) of one paragraph and put `text` after it, as tracked changes by `author`. As in Word: the
 * author's own insertions in the range are taken back, not struck; the author's changes that touch are joined
 * into one; text that is already struck stays as it is. The caret lands after the struck text and the new text.
 * With `drawn` the change is only shown, for that mark, on the words that differ: own insertions are struck too, since
 * they are in the file. A change already drawn there is never written into: the result names the mark (`met`).
 */
export function trackedReplace(doc: DocxDocument, para: string, from: number, to: number, text: string, author: string, typed?: RunProps, drawn?: string): EditResult {
  const p = getParagraph(doc, para);
  const met = p.drawn !== drawn && p.drawn ? p.drawn : drawnRanges(p.inlines).find(([, [a, b]]) => (from === to ? a < from && from < b : a < to && from < b))?.[0];
  if (met) return { inverse: [], changes: [], caret: { para, offset: from }, met };
  const stamp = ` w:author="${escapeXml(author)}" w:date="${new Date().toISOString().slice(0, 19)}Z"`;
  const mine = (i: Inline): boolean => i.type === 'wrap' && revisionAuthor(i.before) === author;
  let changed = false;
  const strike = (list: Inline[]): Inline[] => {
    const out: Inline[] = [];
    let group: Inline[] | null = null;
    for (const i of list) {
      if (i.type === 'wrap' && i.tag === 'w:ins' && mine(i) && !drawn) {
        changed = true;
      } else if (i.type === 'hyperlink' || (i.type === 'wrap' && !DEL.has(i.tag))) {
        const children = strike(i.children);
        if (children.length || drawn) out.push({ ...i, children });
        group = null;
      } else if (i.type === 'wrap' || i.type === 'bookmarkStart' || i.type === 'bookmarkEnd' || (i.type === 'raw' && !i.inRun)) {
        out.push(i);
        group = null;
      } else {
        if (!group) {
          group = [];
          out.push({ type: 'wrap', tag: 'w:del', before: `<w:del w:id="${++doc.maxRevisionId}"${stamp}>`, after: '</w:del>', children: group, drawn });
          changed = true;
        }
        group.push(i);
      }
    }
    return out;
  };
  // `after` is what follows the list in a container that drawing cut in two.
  const rewrite = (list: Inline[], a: number, b: number, after: Inline[] = []): Inline[] => {
    // A hyperlink or content control holding the whole range is edited inside, not split in two.
    let pos = 0;
    for (let k = 0; k < list.length; k++) {
      const it = list[k];
      const end = pos + inlineLength(it);
      if (it.type === 'hyperlink' || (it.type === 'wrap' && !INS.has(it.tag) && !DEL.has(it.tag))) {
        const next: Inline | undefined = withoutDrawn(k + 1 < list.length ? [list[k + 1]] : after)[0];
        const half = next && 'children' in next && deepEqual({ ...it, children: [], cut: true }, { ...next, children: [] }) ? next.children : undefined;
        // A caret at its edge is inside only where drawing cut it there.
        if (pos <= a && b <= end && (a < b || ((pos < a || it.cut) && (a < end || half)))) {
          const copy = list.slice();
          copy[k] = { ...it, children: rewrite(it.children, a - pos, b - pos, half) };
          return copy;
        }
      }
      pos = end;
    }
    const [head, rest] = splitInlines(list, a, drawn);
    const [mid, tail] = splitInlines(rest, b - a, drawn);
    const was = paragraphText(mid);
    // Around a field or someone else's change the quote is struck whole: words alone would not show what is left.
    const whole = !drawn || was.includes(OBJECT_CHAR) || mid.some((i) => i.type === 'wrap');
    const inside: Inline[] = [];
    let [left, at] = [mid, 0];
    for (const [x, y, words] of whole ? [[0, was.length, text] as const] : changedWords(was, text)) {
      const [same, more] = splitInlines(left, x - at, drawn);
      const [old, after] = splitInlines(more, y - x, drawn);
      // An earlier insertion by someone else keeps its w:ins around the new w:del, as Word writes it.
      inside.push(...same, ...strike(old));
      // Text that was all struck already is not replaced again: a second Replace on it adds nothing.
      if (words && (x === y || changed)) {
        const props = withoutExtra(typed ?? propsAt(p.inlines, Math.min(from + x + 1, from + y)), 'w:rPrChange');
        const children = textToBlocks(words, props).flatMap((line, k): Inline[] => (k ? [{ type: 'break', props, kind: 'line' }, ...line.inlines] : line.inlines));
        inside.push({ type: 'wrap', tag: 'w:ins', before: `<w:ins w:id="${++doc.maxRevisionId}"${stamp}>`, after: '</w:ins>', children, drawn });
        changed = true;
      }
      [left, at] = [after, y];
    }
    inside.push(...left);
    if (drawn) return [...head, { type: 'wrap', tag: '', before: '', after: '', children: inside, drawn }, ...tail];
    const out: Inline[] = [];
    // The author's changes of one kind that now touch become one change, as when Word tracks typing.
    for (const it of [...head, ...inside, ...tail]) {
      const prev = out[out.length - 1];
      if (it.type === 'wrap' && prev?.type === 'wrap' && prev.tag === it.tag && (it.tag === 'w:ins' || it.tag === 'w:del') && mine(prev) && mine(it)) {
        out[out.length - 1] = { ...(it.cut ? it : prev), children: normalizeInlines([...prev.children, ...it.children]) };
      } else out.push(it);
    }
    return out;
  };
  const inlines = rewrite(p.inlines, from, to);
  const offset = to + inlinesLength(inlines) - inlinesLength(p.inlines);
  const tx = new Tx(doc);
  // ponytail: undo keeps the paragraph's earlier inlines for every key; record a text op if long insertions cost memory.
  if (changed) tx.apply({ op: 'setInlines', para, inlines });
  return { ...tx.done({ para, offset }), tracked: true };
}

// ---------------------------------------------------------------- comments

export interface CommentRange {
  from: Pos;
  to: Pos;
}

const ID = /w:id="([^"]*)"/;

/** Comment id → its range in the body (from commentRangeStart/End, or the reference mark alone). O(document). */
export function commentRanges(doc: DocxDocument): Map<string, CommentRange> {
  const starts = new Map<string, Pos>();
  const out = new Map<string, CommentRange>();
  for (const p of paragraphs(doc.body.blocks)) {
    let off = 0;
    const walk = (list: Inline[]): void => {
      for (const i of list) {
        if (i.type === 'raw' && !i.text) {
          const x = i.xml;
          if (x.startsWith('<w:commentRangeStart')) {
            const id = ID.exec(x)?.[1];
            if (id != null) starts.set(id, { para: p.id, offset: off });
          } else if (x.startsWith('<w:commentRangeEnd') || x.startsWith('<w:commentReference')) {
            const id = ID.exec(x)?.[1];
            if (id != null && !out.has(id)) {
              const to = { para: p.id, offset: off };
              out.set(id, { from: starts.get(id) ?? to, to });
            }
          }
          continue;
        }
        if (i.type === 'hyperlink' || i.type === 'wrap') walk(i.children);
        else if (i.type === 'text') off += i.text.length;
        else if (i.type === 'raw') off += i.text?.length ?? 0;
        else if (i.type !== 'bookmarkStart' && i.type !== 'bookmarkEnd') off += 1;
      }
    };
    walk(p.inlines);
  }
  return out;
}
