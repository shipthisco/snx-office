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
import { Tx, getParagraph, inlineLength, locate, paragraphs, propsAt, splitInlines, type EditResult, type Patch } from '../model';
import { escapeXml } from '../../core/xml';
import { scanXml, type XEl } from '../io/xml-scan';
import { readParaProps, readRunProps } from '../io/read-props';

const INS = new Set(['w:ins', 'w:moveTo']);
const DEL = new Set(['w:del', 'w:moveFrom']);

type Mode = 'accept' | 'reject';

function changeChild(extras: RawChild[] | undefined, name: string): RawChild | undefined {
  return extras?.find((x) => x.name === name);
}

function withoutExtra<T extends { extras?: RawChild[] }>(p: T, name: string): T {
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
    n += countIn(p.inlines);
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
  return tx.done(caret);
}

/** Replace [from, to) with `text` as tracked changes by `author`; from === to only inserts. */
export function trackedReplace(doc: DocxDocument, para: string, from: number, to: number, text: string, author: string): EditResult {
  const p = getParagraph(doc, para);
  const stamp = ` w:author="${escapeXml(author)}" w:date="${new Date().toISOString().slice(0, 19)}Z"`;
  const props = withoutExtra(propsAt(p.inlines, Math.min(from + 1, to)), 'w:rPrChange');
  const strike = (list: Inline[]): Inline[] => {
    const out: Inline[] = [];
    let group: Inline[] | null = null;
    for (const i of list) {
      if (i.type === 'hyperlink' || (i.type === 'wrap' && !DEL.has(i.tag))) {
        out.push({ ...i, children: strike(i.children) });
        group = null;
      } else if (i.type === 'wrap' || i.type === 'bookmarkStart' || i.type === 'bookmarkEnd' || (i.type === 'raw' && !i.inRun)) {
        out.push(i);
        group = null;
      } else {
        if (!group) {
          group = [];
          out.push({ type: 'wrap', tag: 'w:del', before: `<w:del w:id="${++doc.maxRevisionId}"${stamp}>`, after: '</w:del>', children: group });
        }
        group.push(i);
      }
    }
    return out;
  };
  const rewrite = (list: Inline[], a: number, b: number): Inline[] => {
    // A hyperlink or content control holding the whole range is edited inside, not split in two.
    let pos = 0;
    for (let k = 0; k < list.length; k++) {
      const it = list[k];
      const end = pos + inlineLength(it);
      const holds = a < b ? pos <= a && b <= end : pos < a && a < end;
      if (holds && (it.type === 'hyperlink' || (it.type === 'wrap' && !INS.has(it.tag) && !DEL.has(it.tag)))) {
        const copy = list.slice();
        copy[k] = { ...it, children: rewrite(it.children, a - pos, b - pos) };
        return copy;
      }
      pos = end;
    }
    const [head, rest] = splitInlines(list, a);
    const [mid, tail] = splitInlines(rest, b - a);
    // An earlier insertion in the range keeps its w:ins around the new w:del, as Word writes it.
    const out = [...head, ...strike(mid)];
    if (text) out.push({ type: 'wrap', tag: 'w:ins', before: `<w:ins w:id="${++doc.maxRevisionId}"${stamp}>`, after: '</w:ins>', children: [{ type: 'text', props, text }] });
    return [...out, ...tail];
  };
  const tx = new Tx(doc);
  tx.apply({ op: 'setInlines', para, inlines: rewrite(p.inlines, from, to) });
  return tx.done({ para, offset: to + text.length });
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
