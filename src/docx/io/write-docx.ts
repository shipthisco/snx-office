/**
 * Write the model back to a .docx package. The original package is copied; only parts we own and that changed
 * (or all owned parts with `force`) are regenerated: document.xml, header/footer parts, styles.xml, numbering.xml,
 * plus relationships, content types and new media. Everything else is carried over byte for byte.
 * The writer is stateless: the document model is not modified, so saving repeatedly gives the same result.
 */
import type { DocxDocument, Relationship } from '../model/types';
import { fileBlocks, paragraphs } from '../model/document';
import { OpcPackage, relsPathFor, resolveTarget } from '../../core/zip';
import { NS, XML_HEADER } from '../../core/xml';
import { blocksXml, sectionXmlFor, type WriteCtx } from './write-content';
import { CT, ContentTypes, IMAGE_MIME, ensureNs, numberingXml, relativeTarget, relsXml, rootName, stylesXml } from './write-parts';
import { REL, relIs } from './read-docx';
import { readRels } from './read-parts';

export interface WriteOptions {
  /** Regenerate every owned part even if unchanged (used by round-trip tests). */
  force?: boolean;
}

class RelSet {
  rels: Relationship[];
  changed = false;
  private byKey = new Map<string, string>();
  constructor(readonly part: string, initial: Relationship[]) {
    this.rels = initial.slice();
    for (const r of this.rels) this.byKey.set(this.key(r.type, r.external ? r.target : resolveTarget(part, r.target), !!r.external), r.id);
  }
  private key(type: string, target: string, external: boolean): string {
    return (external ? 'x|' : 'i|') + type + '|' + target;
  }
  private add(type: string, target: string, external: boolean): string {
    const used = new Set(this.rels.map((r) => r.id));
    let n = this.rels.length + 1;
    while (used.has('rId' + n)) n++;
    const id = 'rId' + n;
    const rel: Relationship = { id, type, target };
    if (external) rel.external = true;
    this.rels.push(rel);
    this.changed = true;
    return id;
  }
  forPart(path: string, type: string, prefer?: string): string {
    if (prefer) {
      const r = this.rels.find((x) => x.id === prefer);
      if (r && !r.external && resolveTarget(this.part, r.target) === path) return prefer;
    }
    const k = this.key(type, path, false);
    let id = this.byKey.get(k);
    if (!id) {
      id = this.add(type, relativeTarget(this.part, path), false);
      this.byKey.set(k, id);
    }
    return id;
  }
  forUrl(url: string, prefer?: string): string {
    if (prefer) {
      const r = this.rels.find((x) => x.id === prefer);
      if (r && r.external && r.target === url) return prefer;
    }
    const k = this.key(REL.hyperlink, url, true);
    let id = this.byKey.get(k);
    if (!id) {
      id = this.add(REL.hyperlink, url, true);
      this.byKey.set(k, id);
    }
    return id;
  }
}

const DOC_ROOT = `<w:document xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="${NS.r}" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="${NS.wp}" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w="${NS.w}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" mc:Ignorable="w14">`;

export function writeDocx(doc: DocxDocument, opts: WriteOptions = {}): Uint8Array {
  return writePackage(doc, opts).write();
}

export function writePackage(doc: DocxDocument, opts: WriteOptions = {}): OpcPackage {
  const force = !!opts.force;
  const pkg = doc.pkg;
  const out = new OpcPackage(new Map(pkg.files));
  const ct = ContentTypes.parse(pkg.text('[Content_Types].xml'));
  const relSets = new Map<string, RelSet>();
  const relSet = (part: string): RelSet => {
    let r = relSets.get(part);
    if (!r) {
      r = new RelSet(part, doc.rels.get(part) ?? readRels(pkg.text(relsPathFor(part))));
      relSets.set(part, r);
    }
    return r;
  };
  let docPr = doc.maxDocPrId;
  const usedMedia = new Set<string>();
  const referencedHF = new Set<string>();
  const ctxFor = (part: string): WriteCtx => ({
    relIdForPart(path, type, prefer) {
      if (type.endsWith('/image')) usedMedia.add(path);
      return relSet(part).forPart(path, type, prefer);
    },
    relIdForUrl: (url, prefer) => relSet(part).forUrl(url, prefer),
    relIdForHeaderFooter(path) {
      referencedHF.add(path);
      const kind = doc.headerFooters.get(path)?.kind ?? (path.includes('footer') ? 'footer' : 'header');
      return relSet(part).forPart(path, kind === 'footer' ? REL.footer : REL.header);
    },
    nextDocPrId: () => ++docPr,
  });

  // main document
  const main = doc.mainPart;
  if (force || doc.dirtyParts.has(main) || !pkg.has(main)) {
    const ctx = ctxFor(main);
    const body = blocksXml(ctx, fileBlocks(doc.body.blocks)) + sectionXmlFor(ctx, doc.finalSection);
    const root = ensureNs(doc.rootOpen ?? DOC_ROOT);
    out.setText(main, XML_HEADER + root + (doc.bodyPrefix ?? '') + '<w:body>' + body + `</w:body></${rootName(root)}>`);
    ct.ensureOverride(main, CT.main);
  } else {
    // unchanged body: existing header/footer references stay valid
    for (const r of doc.rels.get(main) ?? []) {
      if (relIs(r, REL.header) || relIs(r, REL.footer)) referencedHF.add(resolveTarget(main, r.target));
    }
  }

  // headers / footers
  for (const hf of doc.headerFooters.values()) {
    const isNew = !pkg.has(hf.id);
    if (isNew && !referencedHF.has(hf.id)) continue;
    if (!force && !isNew && !doc.dirtyParts.has(hf.id)) continue;
    const ctx = ctxFor(hf.id);
    const tagName = hf.kind === 'header' ? 'w:hdr' : 'w:ftr';
    let body = blocksXml(ctx, hf.blocks);
    const last = hf.blocks[hf.blocks.length - 1];
    if (!last || last.type !== 'p') body += '<w:p/>';
    const root = ensureNs(hf.rootOpen ?? `<${tagName} xmlns:w="${NS.w}" xmlns:r="${NS.r}">`);
    out.setText(hf.id, XML_HEADER + root + body + `</${rootName(root)}>`);
    if (isNew) ct.ensureOverride(hf.id, hf.kind === 'header' ? CT.header : CT.footer);
  }

  // styles / numbering
  const mainRels = relSet(main);
  const partFor = (type: string, fallback: string): { path: string; isNew: boolean } => {
    const r = mainRels.rels.find((x) => relIs(x, type) && !x.external);
    if (r) return { path: resolveTarget(main, r.target), isNew: false };
    mainRels.forPart(fallback, type);
    return { path: fallback, isNew: true };
  };
  if (doc.styles.dirty || force || !mainRels.rels.some((r) => relIs(r, REL.styles))) {
    if (doc.styles.styles.size || doc.styles.rootOpen) {
      const { path } = partFor(REL.styles, 'word/styles.xml');
      out.setText(path, stylesXml(doc.styles));
      ct.ensureOverride(path, CT.styles);
    }
  }
  const hasNumbering = doc.numbering.abstracts.size > 0 || doc.numbering.rootOpen !== undefined;
  // As with media and headers: written once something uses it, not when the edit that added it was taken back.
  const newList = [doc.body, ...doc.headerFooters.values()].some((c) => [...paragraphs(c.blocks)].some((p) => doc.numbering.nums.get(p.props.numPr?.numId ?? -1)?.dirty));
  if (hasNumbering && (newList || force)) {
    const { path } = partFor(REL.numbering, 'word/numbering.xml');
    out.setText(path, numberingXml(doc.numbering));
    ct.ensureOverride(path, CT.numbering);
  }

  // new media
  for (const path of usedMedia) {
    const bytes = doc.media.get(path);
    if (bytes && !pkg.has(path)) out.setBytes(path, bytes);
    const ext = path.split('.').pop()?.toLowerCase() ?? '';
    if (IMAGE_MIME[ext]) ct.ensureDefault(ext, IMAGE_MIME[ext]);
  }

  for (const rs of relSets.values()) if (rs.changed) out.setText(relsPathFor(rs.part), relsXml(rs.rels));
  if (ct.changed) out.setText('[Content_Types].xml', ct.xml());
  return out;
}
