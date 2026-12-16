/**
 * Read-only parts shown alongside the body: comments (comments.xml, replies from commentsExtended.xml) and
 * footnotes / endnotes. They are displayed, never rewritten: the original parts round-trip unchanged.
 */
import type { Block, DocComment, Relationship } from '../model/types';
import { plainText } from '../model/inlines';
import { paragraphs } from '../model/document';
import type { OpcPackage } from '../../core/zip';
import { relsPathFor, resolveTarget } from '../../core/zip';
import { kids, scanXml } from './xml-scan';
import { readBlocks, type ReadCtx } from './read-content';
import { readRels } from './read-parts';

const tail = (t: string): string => t.slice(t.lastIndexOf('/') + 1);

function partFor(main: string, rels: Relationship[], type: string): string | undefined {
  const r = rels.find((x) => !x.external && tail(x.type) === type);
  return r ? resolveTarget(main, r.target) : undefined;
}

function ctxFor(base: ReadCtx, pkg: OpcPackage, path: string, src: string): ReadCtx {
  const rels = readRels(pkg.text(relsPathFor(path)));
  return { ...base, src, part: path, rels: new Map(rels.map((r) => [r.id, r])), notes: { f: 0, e: 0, marks: new Map() } };
}

/** Comments of the main part, or undefined when there are none. Malformed parts are ignored. */
export function readComments(pkg: OpcPackage, main: string, rels: Relationship[], base: ReadCtx): DocComment[] | undefined {
  const path = partFor(main, rels, 'comments');
  const src = path ? pkg.text(path) : null;
  if (!path || !src) return undefined;
  try {
    const ctx = ctxFor(base, pkg, path, src);
    const out: DocComment[] = [];
    const byPara = new Map<string, string>();
    for (const c of kids(scanXml(src))) {
      if (c.name !== 'w:comment') continue;
      const blocks = readBlocks(ctx, c).blocks;
      const text = [...paragraphs(blocks)].map((p) => plainText(p.inlines)).join('\n');
      const cm: DocComment = { id: c.attrs['w:id'] ?? String(out.length), author: c.attrs['w:author'] ?? '', text };
      if (c.attrs['w:initials']) cm.initials = c.attrs['w:initials'];
      if (c.attrs['w:date']) cm.date = c.attrs['w:date'];
      out.push(cm);
      // Last paragraph's w14:paraId links replies (commentsExtended).
      let last: string | undefined;
      for (const m of src.slice(c.s, c.e).matchAll(/w14:paraId="([^"]+)"/g)) last = m[1];
      if (last) byPara.set(last, cm.id);
    }
    const extPath = partFor(main, rels, 'commentsExtended');
    const ext = extPath ? pkg.text(extPath) : null;
    if (ext) {
      for (const e of kids(scanXml(ext))) {
        const pid = e.attrs['w15:paraIdParent'];
        const me = byPara.get(e.attrs['w15:paraId'] ?? '');
        const parent = pid ? byPara.get(pid) : undefined;
        const cm = me ? out.find((x) => x.id === me) : undefined;
        if (cm && parent) cm.parent = parent;
      }
    }
    return out;
  } catch {
    return undefined;
  }
}

/** Footnotes or endnotes by id (separators skipped), or undefined. */
export function readNotes(pkg: OpcPackage, main: string, rels: Relationship[], base: ReadCtx, kind: 'footnotes' | 'endnotes'): Map<string, Block[]> | undefined {
  const path = partFor(main, rels, kind);
  const src = path ? pkg.text(path) : null;
  if (!path || !src) return undefined;
  try {
    const ctx = ctxFor(base, pkg, path, src);
    const out = new Map<string, Block[]>();
    const tag = kind === 'footnotes' ? 'w:footnote' : 'w:endnote';
    for (const n of kids(scanXml(src))) {
      if (n.name !== tag) continue;
      const type = n.attrs['w:type'];
      if (type && type !== 'normal') continue;
      const id = n.attrs['w:id'] ?? '';
      ctx.noteMark = base.notes?.marks.get((kind === 'footnotes' ? 'f:' : 'e:') + id);
      out.set(id, readBlocks(ctx, n).blocks);
    }
    return out.size ? out : undefined;
  } catch {
    return undefined;
  }
}
