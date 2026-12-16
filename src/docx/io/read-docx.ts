/** Read a .docx package into the model. The original package is kept for round-trip. */
import type { DocxDocument, HeaderFooter, Relationship } from '../model/types';
import { OpcPackage, relsPathFor, resolveTarget } from '../../core/zip';
import { buildIndex, defaultSection, emptyIndex, newId } from '../model/document';
import { kid, kids, scanXml } from './xml-scan';
import { readBlocks, readSectionIn, type ReadCtx } from './read-content';
import { readNumbering, readRels, readSettings, readStyles, readTheme, rootOpenTag } from './read-parts';
import { readComments, readNotes } from './read-notes';

export const REL = {
  officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  numbering: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
  theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  settings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
  header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
  footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
} as const;

/** Relationship type match ignoring the transitional/strict namespace prefix. */
export function relIs(rel: Relationship, type: string): boolean {
  return rel.type === type || rel.type.endsWith('/' + type.split('/').pop());
}

export function readDocx(data: ArrayBuffer | Uint8Array): DocxDocument {
  return readPackage(OpcPackage.read(data));
}

export function readPackage(pkg: OpcPackage): DocxDocument {
  const rootRels = readRels(pkg.text('_rels/.rels'));
  const office = rootRels.find((r) => relIs(r, REL.officeDocument) && !r.external);
  const mainPart = office ? resolveTarget('', office.target) : 'word/document.xml';
  const src = pkg.text(mainPart);
  if (src == null) throw new Error('Not a Word document: missing ' + mainPart);

  const docRels = readRels(pkg.text(relsPathFor(mainPart)));
  const relPath = (type: string): string | undefined => {
    const r = docRels.find((x) => relIs(x, type) && !x.external);
    return r ? resolveTarget(mainPart, r.target) : undefined;
  };
  const text = (path: string | undefined): string | null => (path ? pkg.text(path) : null);

  const styles = readStyles(text(relPath(REL.styles)));
  const numbering = readNumbering(text(relPath(REL.numbering)));
  const theme = readTheme(text(relPath(REL.theme)));
  const settings = readSettings(text(relPath(REL.settings)));

  const rels = new Map<string, Relationship[]>([[mainPart, docRels]]);
  const ctx: ReadCtx = {
    src,
    part: mainPart,
    rels: new Map(docRels.map((r) => [r.id, r])),
    rCache: new Map(),
    pCache: new Map(),
    maxDocPr: 0,
    notes: { f: 0, e: 0, marks: new Map() },
  };
  const root = scanXml(src);
  const bodyEl = kid(root, 'w:body');
  if (!bodyEl) throw new Error('Not a Word document: no w:body');
  const { blocks, sectPr } = readBlocks(ctx, bodyEl);

  const headerFooters = new Map<string, HeaderFooter>();
  for (const r of docRels) {
    const isHeader = relIs(r, REL.header);
    if ((!isHeader && !relIs(r, REL.footer)) || r.external) continue;
    const path = resolveTarget(mainPart, r.target);
    const hsrc = pkg.text(path);
    if (hsrc == null || headerFooters.has(path)) continue;
    const hRels = readRels(pkg.text(relsPathFor(path)));
    rels.set(path, hRels);
    const hctx: ReadCtx = { ...ctx, src: hsrc, part: path, rels: new Map(hRels.map((x) => [x.id, x])) };
    const hroot = scanXml(hsrc);
    headerFooters.set(path, {
      id: path,
      kind: isHeader ? 'header' : 'footer',
      blocks: readBlocks(hctx, hroot).blocks,
      rootOpen: rootOpenTag(hsrc, hroot),
    });
    ctx.maxDocPr = Math.max(ctx.maxDocPr, hctx.maxDocPr);
  }

  const doc: DocxDocument = {
    pkg,
    mainPart,
    body: { id: 'body', blocks },
    finalSection: sectPr ? readSectionIn(ctx, sectPr) : defaultSection(),
    rootOpen: rootOpenTag(src, root),
    bodyPrefix: src.slice(root.o, bodyEl.s),
    styles,
    numbering,
    theme,
    settings,
    headerFooters,
    rels,
    media: new Map(),
    version: 0,
    listVersion: 0,
    dirtyParts: new Set(),
    maxDocPrId: ctx.maxDocPr,
    maxRevisionId: 0,
    index: emptyIndex(),
  };
  const open = [root];
  for (let el = open.pop(); el; el = open.pop()) {
    const id = Number(el.attrs['w:id']);
    if (id > doc.maxRevisionId) doc.maxRevisionId = id;
    for (const c of kids(el)) open.push(c);
  }
  const comments = readComments(pkg, mainPart, docRels, ctx);
  if (comments?.length) doc.comments = comments;
  const footnotes = readNotes(pkg, mainPart, docRels, ctx, 'footnotes');
  if (footnotes) doc.footnotes = footnotes;
  const endnotes = readNotes(pkg, mainPart, docRels, ctx, 'endnotes');
  if (endnotes) doc.endnotes = endnotes;
  // A document must end with a paragraph so the caret has somewhere to go.
  if (!blocks.length || blocks[blocks.length - 1].type === 'tbl') {
    blocks.push({ type: 'p', id: newId('p'), props: {}, inlines: [], rev: 0 });
    doc.dirtyParts.add(mainPart);
  }
  buildIndex(doc);
  return doc;
}
