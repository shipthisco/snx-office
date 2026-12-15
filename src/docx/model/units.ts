/** Unit conversions. CSS px are 96 per inch. */
export const TWIPS_PER_INCH = 1440;
export const EMU_PER_INCH = 914400;
export const EMU_PER_PX = 9525;

export const twipsToPx = (tw: number): number => tw / 15;
export const pxToTwips = (px: number): number => Math.round(px * 15);
export const twipsToPt = (tw: number): number => tw / 20;
export const ptToTwips = (pt: number): number => Math.round(pt * 20);
export const halfPtToPt = (hp: number): number => hp / 2;
export const halfPtToPx = (hp: number): number => (hp / 2) * (96 / 72);
export const ptToPx = (pt: number): number => pt * (96 / 72);
export const emuToPx = (emu: number): number => emu / EMU_PER_PX;
export const pxToEmu = (px: number): number => Math.round(px * EMU_PER_PX);
export const emuToTwips = (emu: number): number => emu / 635;
/** Border sizes are eighths of a point. */
export const eighthPtToPx = (e: number): number => ptToPx(e / 8);

/** OOXML on/off values: absent val means on. */
export function parseOnOff(v: string | null | undefined): boolean {
  if (v == null) return true;
  return !(v === '0' || v === 'false' || v === 'off' || v === 'none');
}

export function parseIntOr(v: string | null | undefined, fallback?: number): number | undefined {
  if (v == null || v === '') return fallback;
  const n = parseInt(v, 10);
  return Number.isFinite(n) ? n : fallback;
}

/** Highlight colour names → CSS hex (w:highlight). */
export const HIGHLIGHT_COLORS: Record<string, string> = {
  black: '#000000',
  blue: '#0000FF',
  cyan: '#00FFFF',
  green: '#00FF00',
  magenta: '#FF00FF',
  red: '#FF0000',
  yellow: '#FFFF00',
  white: '#FFFFFF',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#C0C0C0',
};
