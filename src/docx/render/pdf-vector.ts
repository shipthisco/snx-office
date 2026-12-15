/**
 * Vector PDF pages: text is real PDF text (selectable, searchable, read by screen readers), drawn with the PDF
 * standard fonts (Helvetica / Times / Courier families) and horizontally scaled so every fragment covers exactly the
 * width the layout gave it — positions match the screen even though the face differs. Borders and shading are
 * vector paths; pictures are embedded once from their original bytes. Fragments the standard fonts cannot encode
 * (CJK, Arabic, emoji...) are drawn as small images of that fragment only.
 */
import {
  PDFDocument, PDFFont, PDFImage, PDFPage, StandardFonts, rgb, LineCapStyle,
  pushGraphicsState, popGraphicsState, setCharacterSqueeze, setWordSpacing, type RGB,
} from 'pdf-lib';
import type { Decor, Frag, PageLayout, PlacedLine } from '../layout';
import { NOTE_SEP } from '../layout/paginate';

const PT = 72 / 96;

export interface VectorEnv {
  /** Original bytes and kind of a media part, or null. */
  imageBytes(target: string): { bytes: Uint8Array; kind: 'png' | 'jpg' | 'other' } | null;
  /** PNG bytes of a picture the PDF cannot embed directly (GIF, BMP...), or null. */
  convertImage?(target: string): Promise<Uint8Array | null>;
  /** PNG bytes of one text fragment drawn by the browser (for text the standard fonts cannot encode), or null. */
  rasterFrag?(f: Frag, text: string): Promise<{ png: Uint8Array; w: number; h: number; top: number } | null>;
  numPages: number;
  sectionPages(section: number): number;
}

type FontKey = 'sans' | 'serif' | 'mono';

const FACES: Record<FontKey, [StandardFonts, StandardFonts, StandardFonts, StandardFonts]> = {
  sans: [StandardFonts.Helvetica, StandardFonts.HelveticaBold, StandardFonts.HelveticaOblique, StandardFonts.HelveticaBoldOblique],
  serif: [StandardFonts.TimesRoman, StandardFonts.TimesRomanBold, StandardFonts.TimesRomanItalic, StandardFonts.TimesRomanBoldItalic],
  mono: [StandardFonts.Courier, StandardFonts.CourierBold, StandardFonts.CourierOblique, StandardFonts.CourierBoldOblique],
};

function familyKey(family: string): FontKey {
  const f = family.toLowerCase();
  if (/mono|courier|consolas|menlo|lucida console/.test(f)) return 'mono';
  if (/sans/.test(f)) return 'sans';
  if (/times|georgia|cambria|garamond|book antiqua|palatino|serif|minion|baskerville|constantia/.test(f)) return 'serif';
  return 'sans';
}

function hexColor(hex: string | null | undefined, fallback = '000000'): RGB {
  const h = (hex && /^#?[0-9a-f]{6}$/i.test(hex) ? hex.replace('#', '') : fallback).toLowerCase();
  return rgb(parseInt(h.slice(0, 2), 16) / 255, parseInt(h.slice(2, 4), 16) / 255, parseInt(h.slice(4, 6), 16) / 255);
}

function cssColor(c: string): RGB {
  if (/^#[0-9a-f]{3}$/i.test(c)) return hexColor('#' + c.slice(1).split('').map((x) => x + x).join(''));
  return hexColor(c);
}

const DASH: Record<string, number[] | undefined> = { dotted: [1, 2], dashed: [4, 3] };

/** Writes pages of one document; fonts and images are embedded once and shared by all pages. */
export class VectorWriter {
  private fonts = new Map<string, { font: PDFFont; chars: Set<number> }>();
  private images = new Map<string, PDFImage | null>();

  constructor(private pdf: PDFDocument, private env: VectorEnv) {}

  async addPage(p: PageLayout): Promise<void> {
    const page = this.pdf.addPage([p.width * PT, p.height * PT]);
    await this.floats(page, p, true);
    for (const part of ['header', 'footer'] as const) {
      const hf = p[part];
      if (!hf) continue;
      for (const d of hf.flow.decor) this.decor(page, d, p.left, hf.y);
      for (const pl of hf.flow.lines) await this.line(page, pl, p.left, hf.y, p);
    }
    if (p.notes) {
      const y = p.notes.y + NOTE_SEP;
      this.hline(page, p.left, p.notes.y + 7, (p.right - p.left) / 3, rgb(0, 0, 0), 0.75, 'solid');
      for (const d of p.notes.flow.decor) this.decor(page, d, p.left, y);
      for (const pl of p.notes.flow.lines) await this.line(page, pl, p.left, y, p);
    }
    for (const d of p.decor) this.decor(page, d, 0, 0);
    for (const pl of p.lines) await this.line(page, pl, 0, 0, p);
    await this.floats(page, p, false);
  }

  private async floats(page: PDFPage, p: PageLayout, behind: boolean): Promise<void> {
    for (const f of p.floats ?? []) {
      if (f.behind !== behind) continue;
      const img = await this.image(f.img.target);
      const box = { x: f.x * PT, y: this.y(page, f.y + f.h), width: f.w * PT, height: f.h * PT };
      if (img) page.drawImage(img, box);
      else page.drawRectangle({ ...box, color: rgb(0.9, 0.91, 0.92) });
    }
  }

  // ------------------------------------------------------------------ primitives (layout px → PDF pt, y flipped)

  private y(page: PDFPage, y: number): number {
    return page.getHeight() - y * PT;
  }

  private decor(page: PDFPage, d: Decor, ox: number, oy: number): void {
    if (d.t === 'rect') {
      page.drawRectangle({ x: (ox + d.x) * PT, y: this.y(page, oy + d.y + d.h), width: d.w * PT, height: d.h * PT, color: cssColor(d.fill) });
      return;
    }
    if (d.style === 'none' || d.style === 'nil') return;
    const color = cssColor(d.color);
    const thickness = Math.max(0.5, d.width) * PT;
    const opts = { thickness, color, dashArray: DASH[d.style], lineCap: LineCapStyle.Butt };
    if (d.style === 'double') {
      // Two thin rules a third of the width apart.
      const t = thickness / 3;
      const horiz = Math.abs(d.y1 - d.y2) < 0.01;
      const off = d.width / 3;
      for (const s of [-1, 1]) {
        const dx = horiz ? 0 : s * off;
        const dy = horiz ? s * off : 0;
        page.drawLine({ start: { x: (ox + d.x1 + dx) * PT, y: this.y(page, oy + d.y1 + dy) }, end: { x: (ox + d.x2 + dx) * PT, y: this.y(page, oy + d.y2 + dy) }, thickness: t, color });
      }
      return;
    }
    page.drawLine({ start: { x: (ox + d.x1) * PT, y: this.y(page, oy + d.y1) }, end: { x: (ox + d.x2) * PT, y: this.y(page, oy + d.y2) }, ...opts });
  }

  private hline(page: PDFPage, x: number, y: number, w: number, color: RGB, width: number, style: string): void {
    page.drawLine({ start: { x: x * PT, y: this.y(page, y) }, end: { x: (x + w) * PT, y: this.y(page, y) }, thickness: width * PT, color, dashArray: DASH[style] });
    if (style === 'double') page.drawLine({ start: { x: x * PT, y: this.y(page, y + width * 2) }, end: { x: (x + w) * PT, y: this.y(page, y + width * 2) }, thickness: width * PT, color });
  }

  private font(f: Frag): { font: PDFFont; chars: Set<number> } {
    const key = familyKey(f.font.family);
    const face = FACES[key][(f.font.bold ? 1 : 0) + (f.font.italic ? 2 : 0)];
    let e = this.fonts.get(face);
    if (!e) {
      const font = this.pdf.embedStandardFont(face);
      e = { font, chars: new Set(font.getCharacterSet()) };
      this.fonts.set(face, e);
    }
    return e;
  }

  private async image(target: string | undefined): Promise<PDFImage | null> {
    if (!target) return null;
    if (this.images.has(target)) return this.images.get(target) ?? null;
    let img: PDFImage | null = null;
    try {
      const src = this.env.imageBytes(target);
      if (src?.kind === 'png') img = await this.pdf.embedPng(src.bytes);
      else if (src?.kind === 'jpg') img = await this.pdf.embedJpg(src.bytes);
      else if (src && this.env.convertImage) {
        const png = await this.env.convertImage(target);
        if (png) img = await this.pdf.embedPng(png);
      }
    } catch {
      img = null;
    }
    this.images.set(target, img);
    return img;
  }

  // ------------------------------------------------------------------ lines

  private async line(page: PDFPage, pl: PlacedLine, ox: number, oy: number, p: PageLayout): Promise<void> {
    const line = pl.line;
    const x0 = ox + pl.x;
    const base = oy + pl.y + line.baseline;
    for (const f of line.frags) {
      switch (f.kind) {
        case 'text':
        case 'field':
        case 'label': {
          const text = this.fieldText(f, p);
          if (text) await this.text(page, f, text, x0 + f.x, base);
          break;
        }
        case 'tab':
          if (f.leader && f.leader !== 'none' && f.w > 4) {
            const st = f.leader === 'dot' || f.leader === 'middleDot' ? 'dotted' : f.leader === 'hyphen' ? 'dashed' : 'solid';
            this.hline(page, x0 + f.x + 2, base - 1, f.w - 4, rgb(0, 0, 0), 1, st);
          }
          break;
        case 'image': {
          if (f.float) break;
          const h = f.h ?? 0;
          const img = await this.image(f.img?.target);
          const box = { x: (x0 + f.x) * PT, y: this.y(page, base), width: f.w * PT, height: h * PT };
          if (img) page.drawImage(img, box);
          else page.drawRectangle({ ...box, color: rgb(0.9, 0.91, 0.92) });
          break;
        }
        default:
          break;
      }
    }
  }

  private fieldText(f: Frag, p: PageLayout): string {
    if (!f.pageField) return f.text;
    if (f.pageField === 'PAGE') return String(p.number);
    if (f.pageField === 'NUMPAGES') return String(this.env.numPages);
    return String(this.env.sectionPages(p.section));
  }

  private async text(page: PDFPage, f: Frag, text: string, x: number, baseline: number): Promise<void> {
    const r = f.run;
    const font = f.font;
    const y = baseline - f.shift;
    const color = f.rev === 'ins' ? '1d7a3a' : f.rev === 'del' ? 'b42318' : r.color && r.color !== 'auto' ? r.color : '000000';
    const fill = hexColor(color);
    const bg = r.highlight ?? (r.shdFill ? '#' + r.shdFill : null);
    if (bg) page.drawRectangle({ x: x * PT, y: this.y(page, y + font.drawDescent), width: f.w * PT, height: (font.drawAscent + font.drawDescent) * PT, color: cssColor(bg) });
    const shown = text.replace(/ /g, ' ');
    const fe = this.font(f);
    let encodable = true;
    for (let i = 0; i < shown.length; i++) {
      if (!fe.chars.has(shown.charCodeAt(i))) {
        encodable = false;
        break;
      }
    }
    if (encodable && !f.rtl) {
      const size = font.sizePx * PT;
      const ws = f.wordSpacing * PT;
      const spaces = ws ? shown.split(' ').length - 1 : 0;
      const natural = fe.font.widthOfTextAtSize(shown, size) + spaces * ws;
      const target = f.w * PT;
      const squeeze = natural > 0 ? Math.max(20, Math.min(400, (100 * target) / natural)) : 100;
      page.pushOperators(pushGraphicsState(), setCharacterSqueeze(squeeze), setWordSpacing(ws));
      page.drawText(shown, { x: x * PT, y: this.y(page, y), size, font: fe.font, color: fill });
      page.pushOperators(popGraphicsState());
    } else if (this.env.rasterFrag) {
      const snap = await this.env.rasterFrag(f, text);
      if (snap) {
        const img = await this.pdf.embedPng(snap.png);
        page.drawImage(img, { x: x * PT, y: this.y(page, baseline - snap.top + snap.h), width: snap.w * PT, height: snap.h * PT });
      }
    }
    const thick = Math.max(0.6, font.sizePx / 16);
    const underline = r.underline ?? (f.rev === 'ins' || f.href ? 'single' : null);
    if (underline && underline !== 'none') {
      const st = /dot/.test(underline) ? 'dotted' : /dash/i.test(underline) ? 'dashed' : underline === 'double' ? 'double' : 'solid';
      const uc = r.underlineColor ? hexColor(r.underlineColor) : fill;
      this.hline(page, x, y + Math.max(1.5, font.drawDescent * 0.45), f.w, uc, /thick|Heavy/.test(underline) ? thick * 2 : thick, st);
    }
    if (r.strike || r.dstrike || f.rev === 'del') this.hline(page, x, y - font.drawAscent * 0.3, f.w, fill, thick, r.dstrike ? 'double' : 'solid');
  }
}
