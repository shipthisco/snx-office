/**
 * Text measurement. Widths are cached per font and text segment (we measure whole words, so hit rates are high).
 * CanvasMeasurer uses the browser's own text engine, i.e. the same shaping the DOM renderer will draw with.
 * FixedMeasurer is a deterministic stand-in for tests and environments without canvas.
 */
import type { FontSpec } from './types';
import { chooseFamily, knownMetrics } from './fonts';

export interface Measurer {
  /** A font for a Word family name, size in px. Cached: the same arguments return the same object. */
  font(family: string, sizePx: number, bold: boolean, italic: boolean): FontSpec;
  /** Advance width of `text` in px (FontSpec.scale applied). */
  width(f: FontSpec, text: string): number;
}

const MAX_PER_FONT = 50_000;

abstract class BaseMeasurer implements Measurer {
  private fonts = new Map<string, FontSpec>();
  private widths = new Map<string, Map<string, number>>();

  font(family: string, sizePx: number, bold: boolean, italic: boolean): FontSpec {
    const size = Math.round(sizePx * 100) / 100;
    const key = `${family}|${size}|${bold ? 1 : 0}${italic ? 1 : 0}`;
    let f = this.fonts.get(key);
    if (!f) {
      f = this.makeFont(key, family, size, bold, italic);
      this.fonts.set(key, f);
    }
    return f;
  }

  width(f: FontSpec, text: string): number {
    if (!text) return 0;
    let m = this.widths.get(f.key);
    if (!m) this.widths.set(f.key, (m = new Map()));
    let w = m.get(text);
    if (w === undefined) {
      w = this.measure(f, text) * f.scale;
      if (m.size > MAX_PER_FONT) m.clear();
      m.set(text, w);
    }
    return w;
  }

  protected abstract makeFont(key: string, family: string, size: number, bold: boolean, italic: boolean): FontSpec;
  protected abstract measure(f: FontSpec, text: string): number;
}

/** Deterministic measurer: every character is `em` × size wide (spaces too). Metrics from the known table. */
export class FixedMeasurer extends BaseMeasurer {
  constructor(private em = 0.5) {
    super();
  }
  protected makeFont(key: string, family: string, size: number, bold: boolean, italic: boolean): FontSpec {
    const k = knownMetrics(family) ?? { ascent: 0.9, descent: 0.25, line: 1.15 };
    const css = `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${size}px "${family}"`;
    return {
      key, css, family: `"${family}"`, sizePx: size, bold, italic, scale: 1,
      ascent: k.ascent * size, descent: k.descent * size, lineHeight: k.line * size,
      drawAscent: k.ascent * size, drawDescent: k.descent * size,
    };
  }
  protected measure(_f: FontSpec, text: string): number {
    return text.length * this.em * _f.sizePx;
  }
}

type Ctx2D = CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D;

function makeContext(): Ctx2D | null {
  try {
    if (typeof OffscreenCanvas !== 'undefined') {
      const c = new OffscreenCanvas(8, 8).getContext('2d');
      if (c) return c;
    }
  } catch {
    /* fall through */
  }
  return null;
}

/** Measures with a 2D canvas context. Returns null from create() when no canvas is available (e.g. jsdom). */
export class CanvasMeasurer extends BaseMeasurer {
  private avail = new Map<string, boolean>();
  private current = '';

  private constructor(private ctx: Ctx2D) {
    super();
  }

  static create(): CanvasMeasurer | null {
    const ctx = makeContext();
    return ctx ? new CanvasMeasurer(ctx) : null;
  }

  /** True when `family` is installed (its glyph widths differ from the generic fallbacks). */
  available(family: string): boolean {
    const k = family.toLowerCase();
    let v = this.avail.get(k);
    if (v === undefined) {
      const probe = 'mmmmmmmmmmlli1WQ@#';
      v = false;
      for (const g of ['monospace', 'serif', 'sans-serif']) {
        this.ctx.font = `72px ${g}`;
        const base = this.ctx.measureText(probe).width;
        this.ctx.font = `72px "${family}", ${g}`;
        if (this.ctx.measureText(probe).width !== base) {
          v = true;
          break;
        }
      }
      this.current = '';
      this.avail.set(k, v);
    }
    return v;
  }

  protected makeFont(key: string, family: string, size: number, bold: boolean, italic: boolean): FontSpec {
    const choice = chooseFamily(family, (f) => this.available(f));
    const css = `${italic ? 'italic ' : ''}${bold ? 'bold ' : ''}${size}px ${choice.css}`;
    this.ctx.font = css;
    this.current = css;
    const tm = this.ctx.measureText('Hg');
    const dA = tm.fontBoundingBoxAscent ?? tm.actualBoundingBoxAscent ?? size * 0.9;
    const dD = tm.fontBoundingBoxDescent ?? tm.actualBoundingBoxDescent ?? size * 0.25;
    const k = knownMetrics(family);
    return {
      key, css, family: choice.css, sizePx: size, bold, italic, scale: choice.scale,
      ascent: k ? k.ascent * size : dA,
      descent: k ? k.descent * size : dD,
      lineHeight: k ? k.line * size : (dA + dD) * 1.02,
      drawAscent: dA,
      drawDescent: dD,
    };
  }

  protected measure(f: FontSpec, text: string): number {
    if (this.current !== f.css) {
      this.ctx.font = f.css;
      this.current = f.css;
    }
    return this.ctx.measureText(text).width;
  }
}

let shared: Measurer | null = null;
/** The process-wide measurer: canvas when available, else fixed-width estimates. */
export function defaultMeasurer(): Measurer {
  return (shared ??= CanvasMeasurer.create() ?? new FixedMeasurer(0.5));
}
