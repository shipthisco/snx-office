/**
 * Font substitution and metrics.
 *
 * Word computes line heights from the font's own vertical metrics. Browsers often lack Office fonts (Calibri,
 * Cambria), so we keep Word's metrics for well-known fonts (em fractions from the fonts' published OS/2 & hhea
 * tables) and use them for layout whatever font ends up drawing the glyphs. When a known font is drawn with a
 * wider substitute, a horizontal scale keeps line breaks close to Word's.
 */

export interface KnownMetrics {
  ascent: number;
  descent: number;
  /** Single line height (em). */
  line: number;
}

const KNOWN: Record<string, KnownMetrics> = {
  calibri: { ascent: 0.952, descent: 0.269, line: 1.221 },
  'calibri light': { ascent: 0.952, descent: 0.269, line: 1.221 },
  carlito: { ascent: 0.952, descent: 0.269, line: 1.221 },
  cambria: { ascent: 0.95, descent: 0.222, line: 1.172 },
  caladea: { ascent: 0.95, descent: 0.222, line: 1.172 },
  'times new roman': { ascent: 0.891, descent: 0.216, line: 1.149 },
  times: { ascent: 0.891, descent: 0.216, line: 1.149 },
  arial: { ascent: 0.905, descent: 0.212, line: 1.149 },
  helvetica: { ascent: 0.905, descent: 0.212, line: 1.149 },
  'courier new': { ascent: 0.833, descent: 0.3, line: 1.133 },
  courier: { ascent: 0.833, descent: 0.3, line: 1.133 },
  georgia: { ascent: 0.917, descent: 0.219, line: 1.136 },
  verdana: { ascent: 1.005, descent: 0.21, line: 1.215 },
  tahoma: { ascent: 1.0, descent: 0.207, line: 1.207 },
  'segoe ui': { ascent: 1.079, descent: 0.251, line: 1.33 },
  aptos: { ascent: 0.939, descent: 0.282, line: 1.221 },
  'trebuchet ms': { ascent: 0.939, descent: 0.222, line: 1.161 },
  garamond: { ascent: 0.862, descent: 0.263, line: 1.125 },
  'book antiqua': { ascent: 0.861, descent: 0.283, line: 1.17 },
  'century gothic': { ascent: 1.006, descent: 0.22, line: 1.226 },
  consolas: { ascent: 0.743, descent: 0.257, line: 1.171 },
};

export function knownMetrics(family: string): KnownMetrics | undefined {
  return KNOWN[family.toLowerCase()];
}

interface Substitute {
  /** Fallback families tried after the real one. */
  fallbacks: string[];
  generic: string;
  /** Width ratio original/fallback when only the last-resort fallback is available. */
  ratio?: { family: string; scale: number };
}

const SUBS: Record<string, Substitute> = {
  calibri: { fallbacks: ['Carlito'], generic: 'sans-serif', ratio: { family: 'Arial', scale: 0.9 } },
  'calibri light': { fallbacks: ['Carlito'], generic: 'sans-serif', ratio: { family: 'Arial', scale: 0.88 } },
  cambria: { fallbacks: ['Caladea', 'Georgia'], generic: 'serif' },
  'times new roman': { fallbacks: ['Tinos', 'Liberation Serif', 'Times'], generic: 'serif' },
  arial: { fallbacks: ['Arimo', 'Liberation Sans', 'Helvetica'], generic: 'sans-serif' },
  'courier new': { fallbacks: ['Cousine', 'Liberation Mono', 'Courier'], generic: 'monospace' },
  consolas: { fallbacks: ['Menlo', 'Monaco', 'Courier New'], generic: 'monospace' },
  'segoe ui': { fallbacks: ['system-ui', 'Helvetica Neue', 'Arial'], generic: 'sans-serif' },
  aptos: { fallbacks: ['Calibri', 'Carlito', 'Helvetica Neue', 'Arial'], generic: 'sans-serif' },
  symbol: { fallbacks: [], generic: 'serif' },
  wingdings: { fallbacks: [], generic: 'serif' },
};

const SERIF_HINT = /serif|times|roman|garamond|georgia|cambria|book|antiqua|minion|palatino|baskerville|caslon|bodoni|century schoolbook|mincho|song/i;
const MONO_HINT = /mono|courier|consolas|menlo|code/i;

function quote(f: string): string {
  return /^[a-z-]+$/i.test(f) && ['serif', 'sans-serif', 'monospace', 'system-ui', 'cursive', 'fantasy'].includes(f) ? f : `"${f.replace(/"/g, '')}"`;
}

export interface FamilyChoice {
  /** CSS family list. */
  css: string;
  /** Horizontal scale to apply (1 unless a known metric-incompatible fallback draws). */
  scale: number;
}

/**
 * CSS family list for a Word font name. `available` reports whether a family is installed; when Calibri and its
 * metric clone are both missing, we draw with Arial scaled to Calibri's average advance.
 */
export function chooseFamily(name: string, available?: (family: string) => boolean): FamilyChoice {
  const key = name.toLowerCase();
  const sub = SUBS[key];
  const generic = sub?.generic ?? (MONO_HINT.test(name) ? 'monospace' : SERIF_HINT.test(name) ? 'serif' : 'sans-serif');
  const list = [name, ...(sub?.fallbacks ?? [])];
  let scale = 1;
  if (sub?.ratio && available) {
    const has = list.some((f) => available(f));
    if (!has) {
      list.push(sub.ratio.family);
      scale = sub.ratio.scale;
    }
  }
  return { css: [...list.map(quote), generic].join(', '), scale };
}
