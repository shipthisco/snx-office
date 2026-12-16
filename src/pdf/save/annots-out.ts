/**
 * Writing our annotations into a pdf-lib document: annotation dictionaries with appearance
 * streams, removal of originals the user deleted or edited, and burning appearances into the page
 * content when flattening.
 */
import { PDFArray, PDFDict, PDFHexString, PDFName, PDFNumber, PDFRef, PDFString, type PDFDocument, type PDFFont, type PDFPage } from 'pdf-lib';
import { hexToRgb, type Annot } from '../annots/model';
import { appearanceContent, quadPoints, STAMP_NAME, SUBTYPE, type TextEncoder } from './appearance';
import { drawImageOps, encodable, rasterImage, type TextRasterizer } from './unicode';

export interface AnnotFonts {
  regular: PDFFont;
  bold: PDFFont;
  /** /Font resources (Helv, HelvB) for appearance streams. */
  res: PDFDict;
  raster: TextRasterizer | null;
  warn(msg: string): void;
}

const round = (v: number) => Math.round(v * 1000) / 1000;

/** Text encoder for a standard font; characters it cannot encode become '?'. */
export function encoder(font: PDFFont): TextEncoder {
  const supported = new Set(font.getCharacterSet());
  const clean = (s: string) =>
    Array.from(s)
      .map((ch) => (supported.has(ch.codePointAt(0)!) ? ch : '?'))
      .join('');
  return {
    encode: (s) => font.encodeText(clean(s)).toString(),
    width: (s, size) => font.widthOfTextAtSize(clean(s), size),
  };
}

export function removeAnnots(page: PDFPage, refs: PDFRef[]): void {
  const arr = page.node.Annots();
  if (!arr) return;
  const drop = new Set(refs.map((r) => r.toString()));
  // Also drop the popups that belong to removed annotations.
  for (let i = 0; i < arr.size(); i++) {
    const ref = arr.get(i);
    if (!(ref instanceof PDFRef) || !drop.has(ref.toString())) continue;
    const d = page.doc.context.lookupMaybe(ref, PDFDict);
    const popup = d?.get(PDFName.of('Popup'));
    if (popup instanceof PDFRef) drop.add(popup.toString());
  }
  for (let i = arr.size() - 1; i >= 0; i--) {
    const ref = arr.get(i);
    if (ref instanceof PDFRef && drop.has(ref.toString())) arr.remove(i);
  }
}

export function appearanceStream(doc: PDFDocument, a: Annot, f: AnnotFonts): PDFRef {
  const ctx = doc.context;
  const resources: Record<string, unknown> = {};
  let gs: string | null = null;
  const blend = a.kind === 'highlight';
  if (a.opacity < 1 || blend) {
    gs = 'GS0';
    const g: Record<string, unknown> = { Type: 'ExtGState', CA: a.opacity, ca: a.opacity };
    if (blend) g['BM'] = 'Multiply';
    resources['ExtGState'] = { GS0: ctx.obj(g as never) };
  }
  let content: string;
  if (a.kind === 'freetext' && !encodable(f.regular, a.contents) && f.raster) {
    // Text Helvetica cannot encode: the platform draws it (see unicode.ts).
    const r = a.rect;
    const w = r[2] - r[0];
    const h = r[3] - r[1];
    const img = f.raster({ text: a.contents, width: w, height: h, fontSize: a.fontSize ?? 12, multiline: true, align: 0, pad: 2 });
    if (!img) throw new Error('text could not be drawn');
    resources['XObject'] = { SnxText: rasterImage(ctx, img, a.color) };
    content = (gs ? `/${gs} gs\n` : '') + drawImageOps('SnxText', r[0], r[1], w, h);
  } else {
    if (a.kind === 'freetext' || a.kind === 'stamp') {
      resources['Font'] = f.res;
      const font = a.kind === 'stamp' ? f.bold : f.regular;
      const text = a.kind === 'stamp' ? (a.label ?? '') : a.contents;
      if (!encodable(font, text)) f.warn(`Some characters of annotation ${a.id} cannot be shown and were replaced by "?".`);
    }
    content = appearanceContent(a, { regular: encoder(f.regular), bold: encoder(f.bold) }, gs);
  }
  const stream = ctx.flateStream(content, {
    Type: 'XObject',
    Subtype: 'Form',
    FormType: 1,
    BBox: a.rect.map((v) => round(v)),
    Matrix: [1, 0, 0, 1, 0, 0],
    Resources: ctx.obj(resources as never),
  });
  return ctx.register(stream);
}

export function annotDict(doc: PDFDocument, a: Annot, page: PDFPage, ap: PDFRef): PDFDict {
  const ctx = doc.context;
  const subtype = SUBTYPE[a.kind];
  if (!subtype) throw new Error(`unknown annotation kind "${a.kind}"`);
  const [r, g, b] = hexToRgb(a.color);
  const created = new Date(a.created || Date.now());
  const modified = new Date(a.modified || Date.now());
  const d = ctx.obj({
    Type: 'Annot',
    Subtype: subtype,
    Rect: a.rect.map(round),
    F: 4,
    P: page.ref,
    C: [round(r), round(g), round(b)],
    AP: { N: ap },
  }) as PDFDict;
  const set = (k: string, v: unknown) => d.set(PDFName.of(k), v instanceof PDFHexString || v instanceof PDFString || v instanceof PDFDict || v instanceof PDFArray ? v : ctx.obj(v as never));
  d.set(PDFName.of('NM'), PDFHexString.fromText(a.id));
  d.set(PDFName.of('M'), PDFString.fromDate(modified));
  d.set(PDFName.of('CreationDate'), PDFString.fromDate(created));
  if (a.author) d.set(PDFName.of('T'), PDFHexString.fromText(a.author));
  if (a.contents) d.set(PDFName.of('Contents'), PDFHexString.fromText(a.contents));
  if (a.opacity < 1) d.set(PDFName.of('CA'), PDFNumber.of(round(a.opacity)));
  const bs = (w: number) => set('BS', { Type: 'Border', W: round(w), S: 'S' });
  switch (a.kind) {
    case 'highlight':
    case 'underline':
    case 'strikeout':
      set('QuadPoints', quadPoints(a.quads ?? []).map(round));
      break;
    case 'ink':
      set('InkList', (a.paths ?? []).map((p) => p.map(round)));
      bs(a.width);
      break;
    case 'rect':
    case 'ellipse':
      bs(a.width);
      if (a.fill) set('IC', hexToRgb(a.fill).map(round));
      break;
    case 'line':
    case 'arrow': {
      const l = a.line ?? [a.rect[0], a.rect[1], a.rect[2], a.rect[3]];
      set('L', l.map(round));
      bs(a.width);
      if (a.kind === 'arrow') set('LE', ['None', 'OpenArrow']);
      break;
    }
    case 'freetext': {
      const [cr, cg, cb] = hexToRgb(a.color);
      d.set(PDFName.of('DA'), PDFString.of(`/Helv ${round(a.fontSize ?? 12)} Tf ${round(cr)} ${round(cg)} ${round(cb)} rg`));
      set('Border', [0, 0, 0]);
      break;
    }
    case 'note':
      set('Name', 'Comment');
      set('Open', false);
      break;
    case 'stamp':
      set('Name', STAMP_NAME[a.label ?? ''] ?? 'Draft');
      if (!a.contents && a.label) d.set(PDFName.of('Contents'), PDFHexString.fromText(a.label));
      break;
  }
  return d;
}

/** Draw appearance XObjects into the page content (flatten), once per page. `cm` places a form whose BBox is not the target rect. */
export function burnIn(page: PDFPage, items: { ap: PDFRef; cm?: string }[]): void {
  const ctx = page.doc.context;
  page.node.normalize();
  const ops = items.map(({ ap, cm }) => {
    const name = page.node.newXObject('SnxFlat', ap).toString();
    return cm ? `q ${cm} cm ${name} Do Q` : `q ${name} Do Q`;
  });
  // Isolate the existing content's graphics state so our drawing lands in user space.
  const start = ctx.register(ctx.stream('q\n'));
  const end = ctx.register(ctx.stream('Q\n' + ops.join('\n') + '\n'));
  page.node.wrapContentStreams(start, end);
}
