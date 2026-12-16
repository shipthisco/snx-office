/** Theme colours and fonts, and their resolution from w:color / w:rFonts / w:shd attributes. */
import type { ColorVal, Fonts, Theme } from './types';

/** The Office 2013+ default theme, used when a document has no theme part. */
export function defaultTheme(): Theme {
  return {
    colors: {
      dk1: '000000',
      lt1: 'FFFFFF',
      dk2: '44546A',
      lt2: 'E7E6E6',
      accent1: '4472C4',
      accent2: 'ED7D31',
      accent3: 'A5A5A5',
      accent4: 'FFC000',
      accent5: '5B9BD5',
      accent6: '70AD47',
      hlink: '0563C1',
      folHlink: '954F72',
    },
    majorFont: { latin: 'Calibri Light', ea: '', cs: '' },
    minorFont: { latin: 'Calibri', ea: '', cs: '' },
  };
}

/** w:themeColor values → scheme slot. */
const THEME_COLOR_SLOT: Record<string, string> = {
  dark1: 'dk1',
  light1: 'lt1',
  dark2: 'dk2',
  light2: 'lt2',
  text1: 'dk1',
  background1: 'lt1',
  text2: 'dk2',
  background2: 'lt2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hyperlink: 'hlink',
  followedHyperlink: 'folHlink',
};

export function themeColorHex(theme: Theme, name: string): string | undefined {
  return theme.colors[THEME_COLOR_SLOT[name] ?? name];
}

/**
 * Resolve a colour to 'RRGGBB', or null for 'auto'/unspecified. Theme colours win over val (val is only Word's
 * cached copy); themeTint/themeShade (hex byte) lighten/darken the luminance.
 */
export function resolveColor(
  theme: Theme,
  c: { val?: string; themeColor?: string; themeTint?: string; themeShade?: string } | undefined
): string | null {
  if (!c) return null;
  let hex = c.themeColor ? themeColorHex(theme, c.themeColor) : undefined;
  if (!hex) hex = c.val && c.val !== 'auto' ? c.val : undefined;
  if (!hex || !/^[0-9a-fA-F]{6}$/.test(hex)) return null;
  if (c.themeColor && (c.themeTint || c.themeShade)) hex = tintShade(hex, c.themeTint, c.themeShade);
  return hex.toUpperCase();
}

export function resolveColorVal(theme: Theme, c: ColorVal | undefined): string | null {
  return resolveColor(theme, c);
}

/** Apply Word-style tint (towards white) / shade (towards black) on HSL luminance. */
export function tintShade(hex: string, tint?: string, shade?: string): string {
  const [h, s, l0] = rgbToHsl(parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16));
  let l = l0;
  if (shade) l = l * (parseInt(shade, 16) / 255);
  if (tint) {
    const t = parseInt(tint, 16) / 255;
    l = l * t + (1 - t);
  }
  const [r, g, b] = hslToRgb(h, s, Math.max(0, Math.min(1, l)));
  return [r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase();
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  r /= 255;
  g /= 255;
  b /= 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
  else if (max === g) h = (b - r) / d + 2;
  else h = (r - g) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = Math.round(l * 255);
    return [v, v, v];
  }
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
  return [Math.round(f(h + 1 / 3) * 255), Math.round(f(h) * 255), Math.round(f(h - 1 / 3) * 255)];
}

/** Resolve a theme font reference (minorHAnsi, majorEastAsia, minorBidi, ...) to a family name. */
export function themeFont(theme: Theme, ref: string): string | undefined {
  const scheme = ref.startsWith('major') ? theme.majorFont : theme.minorFont;
  const slot = ref.replace(/^(major|minor)/, '');
  const name = slot === 'EastAsia' ? scheme.ea : slot === 'Bidi' ? scheme.cs : scheme.latin;
  return name || undefined;
}

/** Resolved font families per script slot. Theme references win over explicit names, as in Word. */
export function resolveFonts(theme: Theme, f: Fonts | undefined): { ascii?: string; hAnsi?: string; eastAsia?: string; cs?: string } {
  if (!f) return {};
  return {
    ascii: (f.asciiTheme && themeFont(theme, f.asciiTheme)) || f.ascii,
    hAnsi: (f.hAnsiTheme && themeFont(theme, f.hAnsiTheme)) || f.hAnsi,
    eastAsia: (f.eastAsiaTheme && themeFont(theme, f.eastAsiaTheme)) || f.eastAsia,
    cs: (f.cstheme && themeFont(theme, f.cstheme)) || f.cs,
  };
}
