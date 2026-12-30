/** Serialising blocks and inlines to WordprocessingML. */
import type { Block, FieldInline, ImageInline, Inline, Paragraph, Section, Table, TableCell, TableRow } from '../model/types';
import { escapeXml } from '../../core/xml';
import { cellPropsXml, paraPropsXml, rowPropsXml, runPropsXml, sectionXml, tablePropsXml, tag } from './write-props';

export interface WriteCtx {
  /** Relationship id (in the part being written) for an internal target part path, adding one if needed. */
  relIdForPart(path: string, type: string, preferId?: string): string;
  /** Relationship id for an external hyperlink URL. */
  relIdForUrl(url: string, preferId?: string): string;
  /** Relationship id for a header/footer part referenced from a section. */
  relIdForHeaderFooter(path: string): string;
  /** A fresh unique wp:docPr id. */
  nextDocPrId(): number;
}

const IMAGE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export function blocksXml(ctx: WriteCtx, blocks: Block[]): string {
  let s = '';
  for (const b of blocks) s += blockXml(ctx, b);
  return s;
}

function blockXml(ctx: WriteCtx, b: Block): string {
  switch (b.type) {
    case 'p':
      return paragraphXml(ctx, b);
    case 'tbl':
      return tableXml(ctx, b);
    case 'wrap':
      return b.before + blocksXml(ctx, b.blocks) + b.after;
    case 'raw':
      return b.xml;
  }
}

export function paragraphXml(ctx: WriteCtx, p: Paragraph): string {
  const sect = p.section ? sectionXmlFor(ctx, p.section) : '';
  const body = paraPropsXml(p.props, sect) + inlinesXml(ctx, p.inlines, false);
  return body ? `<w:p${p.attrs ?? ''}>${body}</w:p>` : `<w:p${p.attrs ?? ''}/>`;
}

export function sectionXmlFor(ctx: WriteCtx, s: Section): string {
  return sectionXml(s, (path) => ctx.relIdForHeaderFooter(path));
}

function tableXml(ctx: WriteCtx, t: Table): string {
  let s = '<w:tbl>' + tablePropsXml(t.props) + '<w:tblGrid>';
  for (const w of t.grid) s += `<w:gridCol w:w="${w}"/>`;
  s += (t.gridExtras ?? '') + '</w:tblGrid>';
  for (const r of t.rows) s += rowXml(ctx, r);
  return s + (t.tail ?? '') + '</w:tbl>';
}

function rowXml(ctx: WriteCtx, r: TableRow): string {
  let s = `<w:tr${r.attrs ?? ''}>${r.tblPrEx ?? ''}${rowPropsXml(r.props)}`;
  for (const c of r.cells) s += cellXml(ctx, c);
  s += (r.tail ?? '') + '</w:tr>';
  return (r.lead ?? '') + (r.wrap ? r.wrap.before + s + r.wrap.after : s);
}

function cellXml(ctx: WriteCtx, c: TableCell): string {
  let body = blocksXml(ctx, c.blocks);
  const last = c.blocks[c.blocks.length - 1];
  if (!last || last.type !== 'p') body += '<w:p/>'; // a cell must end with a paragraph
  const s = `<w:tc>${cellPropsXml(c.props)}${body}</w:tc>`;
  return (c.lead ?? '') + (c.wrap ? c.wrap.before + s + c.wrap.after : s);
}

// ---------------------------------------------------------------- inlines

export function inlinesXml(ctx: WriteCtx, list: Inline[], deleted: boolean): string {
  let s = '';
  for (const i of list) s += inlineXml(ctx, i, deleted);
  return s;
}

function run(rPr: string, body: string): string {
  return `<w:r>${rPr}${body}</w:r>`;
}

function textBody(text: string, deleted: boolean): string {
  const t = deleted ? 'w:delText' : 'w:t';
  // Tabs/newlines that slipped into text become real tab/break elements.
  if (/[\t\n]/.test(text)) {
    let s = '';
    for (const part of text.split(/([\t\n])/)) {
      if (part === '\t') s += '<w:tab/>';
      else if (part === '\n') s += '<w:br/>';
      else if (part) s += textEl(t, part);
    }
    return s;
  }
  return textEl(t, text);
}

function textEl(t: string, text: string): string {
  const preserve = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';
  return `<${t}${preserve}>${escapeXml(text)}</${t}>`;
}

function inlineXml(ctx: WriteCtx, i: Inline, deleted: boolean): string {
  switch (i.type) {
    case 'text':
      return i.text ? run(runPropsXml(i.props), textBody(i.text, deleted)) : '';
    case 'tab':
      return run(runPropsXml(i.props), '<w:tab/>');
    case 'break':
      return run(runPropsXml(i.props), tag('w:br', { 'w:type': i.kind === 'line' ? undefined : i.kind, 'w:clear': i.clear }));
    case 'image':
      return run(runPropsXml(i.props), drawingXml(ctx, i));
    case 'hyperlink': {
      const rId = i.url ? ctx.relIdForUrl(i.url, i.rId) : i.rId;
      const attrs = tag('w:hyperlink', { 'r:id': rId, 'w:anchor': i.anchor, 'w:tooltip': i.tooltip }).slice(0, -2) + (i.attrs ?? '');
      return `${attrs}>${inlinesXml(ctx, i.children, deleted)}</w:hyperlink>`;
    }
    case 'field':
      return fieldXml(ctx, i, deleted);
    case 'bookmarkStart':
      return i.xml ?? tag('w:bookmarkStart', { 'w:id': i.id, 'w:name': i.name });
    case 'bookmarkEnd':
      return i.xml ?? tag('w:bookmarkEnd', { 'w:id': i.id });
    case 'wrap': {
      const del = deleted || i.tag === 'w:del' || i.tag === 'w:moveFrom';
      return i.before + inlinesXml(ctx, i.children, del) + i.after;
    }
    case 'raw': {
      // Word reads a field code as w:delInstrText inside a deletion and as w:instrText outside one, never the other.
      const xml = i.fld === 'instr' ? i.xml.replace(/(<\/?(?:[\w.-]+:)?)(?:delI|i)nstrText/g, deleted ? '$1delInstrText' : '$1instrText') : i.xml;
      return i.inRun ? run(runPropsXml(i.props), xml) : xml;
    }
  }
}

function fieldXml(ctx: WriteCtx, f: FieldInline, deleted: boolean): string {
  // Word does not take w:fldSimple inside a deletion.
  if (f.simple && !deleted) {
    const open = tag('w:fldSimple', { 'w:instr': f.instr }).slice(0, -2) + (f.attrs ?? '');
    return `${open}>${inlinesXml(ctx, f.result, deleted)}</w:fldSimple>`;
  }
  const rPr = runPropsXml(f.props);
  // A simple field written in the long form keeps its lock and dirty flags on the first mark.
  const begin = f.begin ? inlineXml(ctx, f.begin, deleted) : run(rPr, `<w:fldChar w:fldCharType="begin"${f.attrs ?? ''}/>`);
  const code = f.code
    ? inlinesXml(ctx, f.code, deleted)
    : run(rPr, `<${deleted ? 'w:delInstrText' : 'w:instrText'} xml:space="preserve"> ${escapeXml(f.instr)} </${deleted ? 'w:delInstrText' : 'w:instrText'}>`);
  const sep = f.separate ? inlineXml(ctx, f.separate, deleted) : run(rPr, '<w:fldChar w:fldCharType="separate"/>');
  const end = f.end ? inlineXml(ctx, f.end, deleted) : run(rPr, '<w:fldChar w:fldCharType="end"/>');
  return begin + code + sep + inlinesXml(ctx, f.result, deleted) + end;
}

/** The w:drawing XML for an image: original XML when unchanged, patched when resized/re-linked, else generated. */
export function drawingXml(ctx: WriteCtx, img: ImageInline): string {
  const rId = img.target ? ctx.relIdForPart(img.target, IMAGE_REL, img.rId) : img.rId;
  if (img.xml) {
    if (img.cx === img.origCx && img.cy === img.origCy && rId === img.origRId) return img.xml;
    let x = img.xml;
    if (img.cx !== img.origCx || img.cy !== img.origCy) {
      x = x.replace(/<(\w+:)?(extent|ext)\b[^>]*>/g, (t) =>
        /\bcx="/.test(t) ? t.replace(/\bcx="\d+"/, `cx="${img.cx}"`).replace(/\bcy="\d+"/, `cy="${img.cy}"`) : t
      );
    }
    if (rId && img.origRId && rId !== img.origRId) x = x.split(`r:embed="${img.origRId}"`).join(`r:embed="${rId}"`);
    return x;
  }
  const id = ctx.nextDocPrId();
  const name = escapeXml(img.name ?? `Picture ${id}`);
  const descr = img.descr ? ` descr="${escapeXml(img.descr)}"` : '';
  return (
    `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="${NS_WP}">` +
    `<wp:extent cx="${img.cx}" cy="${img.cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${id}" name="${name}"${descr}/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${NS_A}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic xmlns:a="${NS_A}"><a:graphicData uri="${NS_PIC}"><pic:pic xmlns:pic="${NS_PIC}">` +
    `<pic:nvPicPr><pic:cNvPr id="0" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${rId ?? ''}" xmlns:r="${NS_R}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${img.cx}" cy="${img.cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`
  );
}
