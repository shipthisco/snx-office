/**
 * Font availability + metric compensation. Excel column widths are defined in digits of the workbook
 * font (usually Calibri). When that font is not installed (macOS, most Linux), the browser falls back
 * to a wider face and numbers turn into "####". For known families we scale the fallback so its digit
 * width matches the intended font's, which keeps the sheet's layout faithful.
 */

/** Digit advance width (em) of common workbook fonts. */
const DIGIT_EM: Record<string, number> = {
  calibri: 0.5068,
  'calibri light': 0.5068,
  carlito: 0.5068,
  cambria: 0.5537,
  arial: 0.5562,
  'arial narrow': 0.4561,
  helvetica: 0.5562,
  'times new roman': 0.5,
  verdana: 0.6362,
  tahoma: 0.5464,
  'segoe ui': 0.5576,
  consolas: 0.5498,
  'courier new': 0.6001,
};

export const FALLBACK_STACK = '"Segoe UI", Roboto, Helvetica, Arial, sans-serif';

let ctx: CanvasRenderingContext2D | null | undefined;
function measureCtx(): CanvasRenderingContext2D | null {
  if (ctx === undefined) {
    try {
      ctx = typeof document !== 'undefined' ? document.createElement('canvas').getContext('2d') : null;
    } catch {
      ctx = null;
    }
  }
  return ctx;
}

const available = new Map<string, boolean>();
const factors = new Map<string, number>();

function width(font: string, text: string): number {
  const c = measureCtx();
  if (!c) return 0;
  c.font = font;
  return c.measureText(text).width;
}

/** True when the family renders with its own glyphs (classic fallback-width comparison). */
export function fontAvailable(family: string): boolean {
  const key = family.toLowerCase();
  let v = available.get(key);
  if (v === undefined) {
    const sample = 'mmmmmmmmmmlli0123456789WQ';
    const q = `"${family.replace(/"/g, '')}"`;
    v = false;
    for (const base of ['monospace', 'serif', 'sans-serif']) {
      const a = width(`72px ${base}`, sample);
      const b = width(`72px ${q}, ${base}`, sample);
      if (a === 0 && b === 0) {
        // No canvas (tests): assume available, no compensation.
        v = true;
        break;
      }
      if (a !== b) {
        v = true;
        break;
      }
    }
    available.set(key, v);
  }
  return v;
}

/** Font-size multiplier to apply when `family` is missing so the fallback's digits match its width. */
export function sizeFactor(family: string): number {
  const key = family.toLowerCase();
  let f = factors.get(key);
  if (f === undefined) {
    f = 1;
    const want = DIGIT_EM[key];
    if (want && !fontAvailable(family)) {
      const have = width(`100px ${FALLBACK_STACK}`, '0123456789') / 1000;
      if (have > 0) f = Math.min(1.2, Math.max(0.7, want / have));
    }
    factors.set(key, f);
  }
  return f;
}
