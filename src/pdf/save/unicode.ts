/**
 * Text that the standard 14 fonts cannot encode (CJK, Cyrillic, Greek, Arabic, emoji, …).
 * pdf-lib can only embed TrueType through fontkit, which we do not ship, so such text is drawn by
 * the platform's own text engine (shaping, bidi and font fallback included) into an anti-aliased
 * alpha mask and placed in the appearance stream as an image with a soft mask. The text itself
 * stays in the file as Unicode (/Contents, /V), so search, copy and other editors still see it.
 */
import type { PDFContext, PDFFont, PDFRef } from 'pdf-lib';
import { hexToRgb, wrapText } from '../annots/model';

export interface RasterRequest {
  text: string;
  /** Box size in points. */
  width: number;
  height: number;
  fontSize: number;
  bold?: boolean;
  multiline: boolean;
  /** 0 left, 1 centre, 2 right. */
  align: number;
  /** Inner padding in points. */
  pad: number;
  /** Single line text: centre vertically (form fields) instead of top alignment (free text). */
  middle?: boolean;
}

export interface RasterResult {
  /** Pixel size of the mask. */
  w: number;
  h: number;
  /** One byte of coverage per pixel. */
  alpha: Uint8Array;
}

export type TextRasterizer = (r: RasterRequest) => RasterResult | null;

/** True when every character of `s` exists in the font's encoding. */
export function encodable(font: PDFFont, s: string): boolean {
  const set = charsets.get(font) ?? new Set(font.getCharacterSet());
  charsets.set(font, set);
  for (const ch of s) if (ch !== '\n' && ch !== '\r' && !set.has(ch.codePointAt(0)!)) return false;
  return true;
}
const charsets = new WeakMap<PDFFont, Set<number>>();

type Ctx2D = CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D;

function canvas(w: number, h: number): Ctx2D | null {
  const g = globalThis as { OffscreenCanvas?: typeof OffscreenCanvas; document?: Document };
  if (g.OffscreenCanvas) {
    try {
      return new g.OffscreenCanvas(w, h).getContext('2d');
    } catch {
      /* fall through */
    }
  }
  if (g.document) {
    const c = g.document.createElement('canvas');
    c.width = w;
    c.height = h;
    try {
      return c.getContext('2d');
    } catch {
      return null;
    }
  }
  return null;
}

/** Points-to-pixels factor: ~288 dpi, capped so one appearance never exceeds ~4 MP. */
export function rasterScale(wPt: number, hPt: number): number {
  return Math.max(1, Math.min(4, Math.sqrt(4_000_000 / Math.max(1, wPt * hPt))));
}

/** The platform text rasterizer, or null where no 2D canvas exists (then text falls back to '?'). */
export function platformRasterizer(): TextRasterizer | null {
  const probe = canvas(1, 1);
  if (!probe || typeof probe.fillText !== 'function') return null;
  return (r) => {
    const s = rasterScale(r.width, r.height);
    const w = Math.max(1, Math.ceil(r.width * s));
    const h = Math.max(1, Math.ceil(r.height * s));
    const c = canvas(w, h);
    if (!c) return null;
    const px = r.fontSize * s;
    c.font = `${r.bold ? 'bold ' : ''}${px}px Helvetica, Arial, "Noto Sans", "PingFang SC", "Hiragino Sans", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif`;
    c.fillStyle = '#000';
    c.textBaseline = 'alphabetic';
    const inner = (r.width - r.pad * 2) * s;
    const lines = r.multiline ? wrapText(r.text, inner, (t) => c.measureText(t).width) : [r.text.replace(/[\r\n]+/g, ' ')];
    const lh = px * 1.2;
    let y = r.middle && !r.multiline ? (h + px * 0.7) / 2 : r.pad * s + px * 0.9;
    for (const ln of lines) {
      const tw = c.measureText(ln).width;
      const x = r.align === 1 ? (w - tw) / 2 : r.align === 2 ? w - r.pad * s - tw : r.pad * s;
      c.fillText(ln, x, y);
      y += lh;
    }
    const img = c.getImageData(0, 0, w, h).data;
    const alpha = new Uint8Array(w * h);
    for (let i = 0; i < alpha.length; i++) alpha[i] = img[i * 4 + 3];
    return { w, h, alpha };
  };
}

/**
 * A form XObject drawing the raster over `box` ([x, y, w, h] in the XObject's space) in `color`.
 * Returns the content operators and the resources to merge into the appearance.
 */
export function rasterImage(ctx: PDFContext, r: RasterResult, color: string): PDFRef {
  const [cr, cg, cb] = hexToRgb(color).map((v) => Math.round(v * 255));
  const rgb = new Uint8Array(r.w * r.h * 3);
  for (let i = 0; i < rgb.length; i += 3) {
    rgb[i] = cr;
    rgb[i + 1] = cg;
    rgb[i + 2] = cb;
  }
  const mask = ctx.register(ctx.flateStream(r.alpha, { Type: 'XObject', Subtype: 'Image', Width: r.w, Height: r.h, ColorSpace: 'DeviceGray', BitsPerComponent: 8 }));
  return ctx.register(
    ctx.flateStream(rgb, { Type: 'XObject', Subtype: 'Image', Width: r.w, Height: r.h, ColorSpace: 'DeviceRGB', BitsPerComponent: 8, SMask: mask })
  );
}

const n = (v: number) => String(Math.round(v * 1000) / 1000);

/** Operators that paint image /`name` over the box [x, y, w, h]. */
export function drawImageOps(name: string, x: number, y: number, w: number, h: number): string {
  return `q ${n(w)} 0 0 ${n(h)} ${n(x)} ${n(y)} cm /${name} Do Q`;
}
