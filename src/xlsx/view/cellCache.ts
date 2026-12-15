/**
 * Caches that make painting cheap:
 *  - StyleCache: per cell-format (xf) drawing data — CSS font (per device scale), text/fill colours,
 *    border specs, alignment. Built once per xf.
 *  - DisplayCache: per cell display text (number format applied), colour, alignment and measured width.
 *    Keyed by row * 16384 + col; invalidated by range on edits, entirely on zoom/sheet change.
 *  - Text width cache per font string.
 */
import type { Border, BorderStyle, Color, Fill, Font, RichRun, Scalar, Sheet, StyleSheet } from '../model';
import { T_BLANK, T_NUM, T_STR, T_BOOL } from '../model';
import { formatValue } from '../../formula/numfmt';
import { FALLBACK_STACK, sizeFactor } from './fonts';

export type HAlign = 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';

export interface EdgeSpec {
  style: BorderStyle;
  color: string;
}

export interface XfRender {
  /** Font size in pt. */
  sizePt: number;
  /** CSS font without size, e.g. 'italic bold "Calibri"', completed with a px size per scale. */
  fontPrefix: string;
  family: string;
  color: string;
  underline: boolean;
  doubleUnderline: boolean;
  strike: boolean;
  /** Fill colour or null (no fill). */
  fill: string | null;
  left: EdgeSpec | null;
  right: EdgeSpec | null;
  top: EdgeSpec | null;
  bottom: EdgeSpec | null;
  diagUp: EdgeSpec | null;
  diagDown: EdgeSpec | null;
  hasBorder: boolean;
  halign: HAlign | 'general';
  valign: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
  wrap: boolean;
  shrink: boolean;
  indent: number;
  rotation: number;
  numFmt: string;
}

const FALLBACK_FONTS = ', ' + FALLBACK_STACK;

/** Approximate coverage of OOXML pattern fills (rendered as a blend of fg over bg). */
const PATTERN_ALPHA: Record<string, number> = {
  gray125: 0.125, gray0625: 0.0625, lightGray: 0.25, mediumGray: 0.5, darkGray: 0.75,
};

function blend(fg: string, bg: string, a: number): string {
  const p = (h: string, i: number): number => parseInt(h.slice(i, i + 2), 16);
  const mix = (i: number): string => Math.round(p(fg, i) * a + p(bg, i) * (1 - a)).toString(16).padStart(2, '0');
  return '#' + mix(1) + mix(3) + mix(5);
}

function quoteFamily(name: string): string {
  return /^[\w-]+$/.test(name) ? name : `"${name.replace(/"/g, '')}"`;
}

export function fontPrefix(font: Font): string {
  return `${font.i ? 'italic ' : ''}${font.b ? 'bold ' : ''}`;
}

export function cssFont(prefix: string, family: string, px: number): string {
  return `${prefix}${px.toFixed(2)}px ${quoteFamily(family)}${FALLBACK_FONTS}`;
}

export class StyleCache {
  private items: (XfRender | undefined)[] = [];
  private fonts = new Map<string, string>();

  constructor(private styles: StyleSheet, private minorFont: string, private majorFont: string) {}

  clear(): void {
    this.items = [];
    this.fonts.clear();
  }

  fontFamily(font: Font): string {
    if (font.scheme === 'minor') return this.minorFont || font.name || 'Calibri';
    if (font.scheme === 'major') return this.majorFont || font.name || 'Calibri';
    return font.name || 'Calibri';
  }

  fillColor(fill: Fill | undefined): string | null {
    if (!fill) return null;
    const colors = this.styles.colors;
    const pt = fill.patternType;
    if (fill.gradient && fill.gradient.stops.length) return colors.css(fill.gradient.stops[0]!.color, null);
    if (!pt || pt === 'none') return null;
    if (pt === 'solid') return colors.css(fill.fg, null) ?? colors.css(fill.bg, null);
    const fg = colors.css(fill.fg, '#000000')!;
    const bg = colors.css(fill.bg, '#FFFFFF')!;
    return blend(fg, bg, PATTERN_ALPHA[pt] ?? 0.5);
  }

  private edge(e: Border['left'], fallback = '#000000'): EdgeSpec | null {
    if (!e || !e.style) return null;
    return { style: e.style, color: this.styles.colors.css(e.color, fallback)! };
  }

  get(xf: number): XfRender {
    let r = this.items[xf];
    if (r) return r;
    const st = this.styles.resolve(xf);
    const f = st.font;
    const a = st.alignment;
    const b = st.border;
    const family = this.fontFamily(f);
    r = {
      sizePt: f.sz ?? 11,
      fontPrefix: fontPrefix(f),
      family,
      color: this.styles.colors.css(f.color, '#000000') ?? '#000000',
      underline: !!f.u && f.u !== 'none',
      doubleUnderline: f.u === 'double' || f.u === 'doubleAccounting',
      strike: !!f.strike,
      fill: this.fillColor(st.fill),
      left: this.edge(b.left),
      right: this.edge(b.right),
      top: this.edge(b.top),
      bottom: this.edge(b.bottom),
      diagUp: b.diagonalUp ? this.edge(b.diagonal) : null,
      diagDown: b.diagonalDown ? this.edge(b.diagonal) : null,
      hasBorder: false,
      halign: a.horizontal ?? 'general',
      valign: a.vertical ?? 'bottom',
      wrap: !!a.wrapText,
      shrink: !!a.shrinkToFit,
      indent: a.indent ?? 0,
      rotation: a.textRotation ?? 0,
      numFmt: st.numFmt,
    };
    r.hasBorder = !!(r.left || r.right || r.top || r.bottom || r.diagUp || r.diagDown);
    this.items[xf] = r;
    return r;
  }

  /** CSS font string at a device scale (zoom × devicePixelRatio). */
  font(x: XfRender, scale: number): string {
    return this.fontFor(x.fontPrefix, x.family, x.sizePt, scale);
  }

  fontFor(prefix: string, family: string, sizePt: number, scale: number): string {
    const key = prefix + '|' + family + '|' + sizePt + '|' + scale;
    let s = this.fonts.get(key);
    if (!s) {
      s = cssFont(prefix, family, (sizePt * 96 / 72) * scale * sizeFactor(family));
      this.fonts.set(key, s);
    }
    return s;
  }

  /** Drawing data for one rich-text run. */
  runStyle(run: RichRun, base: XfRender): { prefix: string; family: string; sizePt: number; color: string; underline: boolean; strike: boolean } {
    const f = run.font;
    if (!f) return { prefix: base.fontPrefix, family: base.family, sizePt: base.sizePt, color: base.color, underline: base.underline, strike: base.strike };
    const family = f.name || f.scheme ? this.fontFamily(f) : base.family;
    return {
      prefix: fontPrefix(f),
      family,
      sizePt: f.sz ?? base.sizePt,
      color: f.color ? this.styles.colors.css(f.color as Color, base.color)! : base.color,
      underline: !!f.u && f.u !== 'none',
      strike: !!f.strike,
    };
  }
}

/** Measures text with a 2D context, caching widths per font. */
export class TextMeasurer {
  private byFont = new Map<string, Map<string, number>>();
  private size = 0;
  constructor(private ctx: CanvasRenderingContext2D) {}

  width(font: string, text: string): number {
    let m = this.byFont.get(font);
    if (!m) this.byFont.set(font, (m = new Map()));
    let w = m.get(text);
    if (w === undefined) {
      if (this.ctx.font !== font) this.ctx.font = font;
      w = this.ctx.measureText(text).width;
      if (++this.size > 200000) {
        this.byFont.clear();
        this.size = 0;
        this.byFont.set(font, (m = new Map()));
      }
      m.set(text, w);
    }
    return w;
  }

  clear(): void {
    this.byFont.clear();
    this.size = 0;
  }
}

/** Display data for one cell. */
export interface CellDisplay {
  text: string;
  color: string;
  /** Effective horizontal alignment after 'general' resolution. */
  align: 'left' | 'center' | 'right';
  /** Numbers / dates: never overflow, show #### when too wide. */
  numeric: boolean;
  /** Numeric value when the format is General (narrow columns re-round it to fit). */
  general?: number;
  xf: number;
  rich?: RichRun[];
  /** `*x` repeat fill from the number format. */
  fill?: { char: string; at: number };
  /** Measured width in device px at the scale the cache was built for (-1 = not measured). */
  width: number;
  /** Wrapped lines, cached for a given width. */
  lines?: string[];
  linesFor?: number;
}

const EMPTY_DISPLAY: CellDisplay = { text: '', color: '#000000', align: 'left', numeric: false, xf: 0, width: 0 };

/** Formatted value of one cell — also used for copy, CSV export and autofit. */
export function formatCell(sheet: Sheet, row: number, col: number, date1904: boolean): { text: string; color: string | null; fill?: { char: string; at: number } } {
  const v = sheet.getValue(row, col);
  if (v === null) return { text: '', color: null };
  const st = sheet.ctx.styles.resolve(sheet.getStyle(row, col));
  return formatValue(v, st.numFmt, { date1904 });
}

export class DisplayCache {
  private map = new Map<number, CellDisplay>();

  constructor(
    private sheet: Sheet,
    private styles: StyleCache,
    private date1904: boolean
  ) {}

  clear(): void {
    this.map.clear();
  }

  /** Drop cached entries for a range (edits). */
  invalidate(r1: number, c1: number, r2: number, c2: number): void {
    const area = (r2 - r1 + 1) * (c2 - c1 + 1);
    if (area > this.map.size) {
      for (const k of this.map.keys()) {
        const r = Math.floor(k / 16384);
        const c = k - r * 16384;
        if (r >= r1 && r <= r2 && c >= c1 && c <= c2) this.map.delete(k);
      }
    } else {
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) this.map.delete(r * 16384 + c);
    }
  }

  /** Display data for a cell; EMPTY_DISPLAY (text '') when it has no value. */
  get(row: number, col: number): CellDisplay {
    const key = row * 16384 + col;
    let d = this.map.get(key);
    if (d) return d;
    const sheet = this.sheet;
    const t = sheet.cells.type(row, col);
    if (t <= T_BLANK) return EMPTY_DISPLAY;
    const v: Scalar = sheet.decode(t, sheet.cells.payload(row, col));
    const xf = sheet.cells.style(row, col);
    const xr = this.styles.get(xf);
    const res = formatValue(v, xr.numFmt, { date1904: this.date1904 });
    const numeric = t === T_NUM;
    let align: CellDisplay['align'];
    switch (xr.halign) {
      case 'center':
      case 'centerContinuous':
      case 'distributed':
        align = 'center';
        break;
      case 'right':
        align = 'right';
        break;
      case 'general':
        align = numeric ? 'right' : t === T_BOOL || t > T_STR + 1 ? 'center' : 'left';
        break;
      default:
        align = 'left';
    }
    d = { text: res.text, color: res.color ?? xr.color, align, numeric, xf, width: -1 };
    if (numeric && (xr.numFmt === 'General' || xr.numFmt === 'general' || xr.numFmt === '')) d.general = v as number;
    if (res.fill) d.fill = res.fill;
    if (t === T_STR) {
      const rich = sheet.getRich(row, col);
      if (rich && rich.length > 1) d.rich = rich;
    }
    if (this.map.size > 100000) this.map.clear();
    this.map.set(key, d);
    return d;
  }
}

/**
 * Excel's General format in a narrow column: drop decimals (rounding) until the number fits, then try
 * scientific notation; null when nothing fits (the caller shows ####).
 */
export function fitGeneral(v: number, fits: (s: string) => boolean): string | null {
  const neg = v < 0;
  const a = Math.abs(v);
  if (a >= 1e-4 && a < 1e11) {
    const intDigits = a >= 1 ? Math.floor(Math.log10(a)) + 1 : 1;
    for (let dec = Math.max(0, 10 - intDigits); dec >= 0; dec--) {
      let t = (neg ? -a : a).toFixed(dec);
      if (t.includes('.')) t = t.replace(/0+$/, '').replace(/\.$/, '');
      if (t === '-0') t = '0';
      if (fits(t)) return t;
    }
  }
  if (a === 0) return fits('0') ? '0' : null;
  for (let p = 5; p >= 0; p--) {
    const [m, e] = a.toExponential(p).split('e') as [string, string];
    const mant = m.includes('.') ? m.replace(/0+$/, '').replace(/\.$/, '') : m;
    const exp = Math.abs(+e);
    const t = (neg ? '-' : '') + mant + 'E' + (+e < 0 ? '-' : '+') + (exp < 10 ? '0' : '') + exp;
    if (fits(t)) return t;
  }
  return null;
}
