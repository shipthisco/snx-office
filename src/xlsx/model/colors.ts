/**
 * Colour resolution: ARGB, legacy indexed palette, theme colours with tint. Output is CSS "#RRGGBB"
 * (or null for automatic/none). Results are memoised by colour key.
 */
import type { Color, ThemeColors } from './types';

/** The 64-entry legacy palette from the OOXML spec (index 64 = system foreground, 65 = background). */
export const DEFAULT_INDEXED: readonly string[] = (
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF ' +
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF ' +
  '800000 008000 000080 808000 800080 008080 C0C0C0 808080 ' +
  '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF ' +
  '000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF ' +
  '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 ' +
  '3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 ' +
  '003366 339966 003300 333300 993300 993366 333399 333333 ' +
  '000000 FFFFFF'
).split(' ');

/** Office 2007-2010 default theme, used when the package has no theme part. */
export const DEFAULT_THEME: ThemeColors = {
  colors: ['FFFFFF', '000000', 'EEECE1', '1F497D', '4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646', '0000FF', '800080'],
  majorFont: 'Cambria',
  minorFont: 'Calibri',
};

export class ColorResolver {
  private cache = new Map<string, string | null>();

  constructor(
    public theme: ThemeColors = DEFAULT_THEME,
    public indexed: readonly string[] = DEFAULT_INDEXED
  ) {}

  /** CSS colour for an OOXML colour; `fallback` is returned for auto / missing. */
  css(c: Color | undefined, fallback: string | null = null): string | null {
    if (!c) return fallback;
    const key = colorKey(c);
    let v = this.cache.get(key);
    if (v === undefined) {
      v = this.compute(c);
      this.cache.set(key, v);
    }
    return v ?? fallback;
  }

  private compute(c: Color): string | null {
    let hex: string | undefined;
    if (c.rgb) hex = c.rgb.length === 8 ? c.rgb.slice(2) : c.rgb;
    else if (c.theme !== undefined) hex = this.theme.colors[c.theme];
    else if (c.indexed !== undefined) hex = this.indexed[c.indexed];
    if (!hex || !/^[0-9a-fA-F]{6}$/.test(hex)) return null;
    if (c.tint) hex = applyTint(hex, c.tint);
    return '#' + hex.toUpperCase();
  }
}

export function colorKey(c: Color): string {
  return `${c.rgb ?? ''}|${c.theme ?? ''}|${c.indexed ?? ''}|${c.tint ?? ''}|${c.auto ? 1 : ''}`;
}

/** Excel tint: scale HSL luminance towards black (tint < 0) or white (tint > 0). */
export function applyTint(hex: string, tint: number): string {
  const r = parseInt(hex.slice(0, 2), 16) / 255;
  const g = parseInt(hex.slice(2, 4), 16) / 255;
  const b = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
    else if (max === g) h = (b - r) / d + 2;
    else h = (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const [nr, ng, nb] = hslToRgb(h, s, Math.min(1, Math.max(0, l)));
  return [nr, ng, nb].map((x) => Math.round(x * 255).toString(16).padStart(2, '0')).join('');
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const f = (t: number): number => {
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
}
