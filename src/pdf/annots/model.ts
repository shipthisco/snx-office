/**
 * Annotation model (pure, no DOM). Geometry is stored in PDF user space of the page it belongs to
 * (points, y up), so zoom and rotation never touch it and save can write it as-is.
 * Rect convention everywhere: [left, bottom, right, top].
 */

export type Rect = [number, number, number, number];

export type AnnotKind = 'highlight' | 'underline' | 'strikeout' | 'ink' | 'freetext' | 'note' | 'rect' | 'ellipse' | 'line' | 'arrow' | 'stamp';

export const MARKUP_KINDS: readonly AnnotKind[] = ['highlight', 'underline', 'strikeout'];
export const STAMP_LABELS = ['APPROVED', 'REJECTED', 'DRAFT'] as const;
export type StampLabel = (typeof STAMP_LABELS)[number];

export interface Annot {
  id: string;
  kind: AnnotKind;
  /** Entry key of the page (see pages.ts). */
  page: number;
  /** Bounds in PDF user space. Kept in sync with the geometry by normalize(). */
  rect: Rect;
  /** '#rrggbb' stroke / text / markup colour. */
  color: string;
  opacity: number;
  /** Stroke width in points (ink, shapes, lines). */
  width: number;
  author: string;
  /** ISO dates. */
  created: string;
  modified: string;
  /** Comment text; the visible text for free text boxes. */
  contents: string;
  /** Text markup: one rect per line run. */
  quads?: Rect[];
  /** Ink: strokes as flat [x0, y0, x1, y1, …]. */
  paths?: number[][];
  /** Line and arrow: [x1, y1, x2, y2]. */
  line?: [number, number, number, number];
  /** Free text font size (pt). */
  fontSize?: number;
  /** Stamp text. */
  label?: string;
  /** Interior colour for rect/ellipse, null = none. */
  fill?: string | null;
  /** pdf.js id ("12R") when the annotation came from the file. */
  sourceId?: string;
  /** Imported annotation that we cannot redraw faithfully (e.g. image stamp): only deletable. */
  locked?: boolean;
  /** Imported and untouched: pdf.js still paints the original appearance; we only hit-test it. */
  pristine?: boolean;
  /** Imported without an appearance stream that pdf.js would paint (e.g. a sticky note with no /AP): the overlay draws it. */
  overlayPaint?: boolean;
}

export const NOTE_SIZE = 20;

let idSeq = 0;
export function newId(): string {
  idSeq++;
  return 'snx-' + Date.now().toString(36) + '-' + idSeq.toString(36);
}

export function clone(a: Annot): Annot {
  return {
    ...a,
    rect: [...a.rect] as Rect,
    quads: a.quads?.map((q) => [...q] as Rect),
    paths: a.paths?.map((p) => p.slice()),
    line: a.line ? ([...a.line] as Annot['line']) : undefined,
  };
}

export function unionRects(rs: readonly Rect[]): Rect {
  let l = Infinity,
    b = Infinity,
    r = -Infinity,
    t = -Infinity;
  for (const q of rs) {
    l = Math.min(l, q[0], q[2]);
    b = Math.min(b, q[1], q[3]);
    r = Math.max(r, q[0], q[2]);
    t = Math.max(t, q[1], q[3]);
  }
  return Number.isFinite(l) ? [l, b, r, t] : [0, 0, 0, 0];
}

export function normRect(q: Rect): Rect {
  return [Math.min(q[0], q[2]), Math.min(q[1], q[3]), Math.max(q[0], q[2]), Math.max(q[1], q[3])];
}

/** Recompute `rect` from the geometry (with room for the stroke). Mutates and returns `a`. */
export function normalize(a: Annot): Annot {
  const pad = a.width / 2 + 1;
  if (a.quads?.length) a.rect = unionRects(a.quads);
  else if (a.paths?.length) {
    const r = boundsOfPaths(a.paths);
    a.rect = [r[0] - pad, r[1] - pad, r[2] + pad, r[3] + pad];
  } else if (a.line) {
    const [x1, y1, x2, y2] = a.line;
    const head = a.kind === 'arrow' ? arrowSize(a.width) : 0;
    const p = pad + head;
    a.rect = [Math.min(x1, x2) - p, Math.min(y1, y2) - p, Math.max(x1, x2) + p, Math.max(y1, y2) + p];
  } else a.rect = normRect(a.rect);
  return a;
}

export function boundsOfPaths(paths: readonly number[][]): Rect {
  let l = Infinity,
    b = Infinity,
    r = -Infinity,
    t = -Infinity;
  for (const p of paths)
    for (let i = 0; i + 1 < p.length; i += 2) {
      if (p[i] < l) l = p[i];
      if (p[i] > r) r = p[i];
      if (p[i + 1] < b) b = p[i + 1];
      if (p[i + 1] > t) t = p[i + 1];
    }
  return Number.isFinite(l) ? [l, b, r, t] : [0, 0, 0, 0];
}

export function arrowSize(width: number): number {
  return Math.max(6, width * 4);
}

/** Move by (dx, dy) in PDF units. Returns a new annotation. */
export function translate(a: Annot, dx: number, dy: number): Annot {
  const c = clone(a);
  const mv = (q: Rect): Rect => [q[0] + dx, q[1] + dy, q[2] + dx, q[3] + dy];
  c.rect = mv(c.rect);
  if (c.quads) c.quads = c.quads.map(mv);
  if (c.paths) c.paths = c.paths.map((p) => p.map((v, i) => v + (i % 2 ? dy : dx)));
  if (c.line) c.line = [c.line[0] + dx, c.line[1] + dy, c.line[2] + dx, c.line[3] + dy];
  return c;
}

/** Map the geometry linearly from the current bounds onto `to`. Returns a new annotation. */
export function resize(a: Annot, to: Rect): Annot {
  const c = clone(a);
  const from = a.rect;
  const n = normRect(to);
  const sx = from[2] - from[0] ? (n[2] - n[0]) / (from[2] - from[0]) : 1;
  const sy = from[3] - from[1] ? (n[3] - n[1]) / (from[3] - from[1]) : 1;
  const X = (x: number) => n[0] + (x - from[0]) * sx;
  const Y = (y: number) => n[1] + (y - from[1]) * sy;
  if (c.quads) c.quads = c.quads.map((q) => [X(q[0]), Y(q[1]), X(q[2]), Y(q[3])]);
  if (c.paths) c.paths = c.paths.map((p) => p.map((v, i) => (i % 2 ? Y(v) : X(v))));
  if (c.line) c.line = [X(c.line[0]), Y(c.line[1]), X(c.line[2]), Y(c.line[3])];
  c.rect = n;
  if (c.paths || c.line || c.quads) normalize(c);
  return c;
}

/** True if the kind can be moved/resized (markup follows text; notes have a fixed icon size). */
export function canResize(a: Annot): boolean {
  return !a.locked && a.kind !== 'note' && !MARKUP_KINDS.includes(a.kind);
}
export function canMove(a: Annot): boolean {
  return !a.locked && !MARKUP_KINDS.includes(a.kind);
}

/**
 * Drop points closer than `minDist` to the previous kept point (ink smoothing on input). Keeps the
 * first and last points. `pts` is flat [x, y, …].
 */
export function simplifyPath(pts: readonly number[], minDist: number): number[] {
  if (pts.length <= 4) return pts.slice();
  const out = [pts[0], pts[1]];
  const d2 = minDist * minDist;
  for (let i = 2; i + 1 < pts.length - 2; i += 2) {
    const dx = pts[i] - out[out.length - 2];
    const dy = pts[i + 1] - out[out.length - 1];
    if (dx * dx + dy * dy >= d2) out.push(pts[i], pts[i + 1]);
  }
  out.push(pts[pts.length - 2], pts[pts.length - 1]);
  return out;
}

/**
 * Merge selection rectangles (already in PDF space) into one rect per text line run: rects that
 * overlap vertically by more than half the smaller height and touch horizontally are joined.
 */
export function mergeLineRects(rects: readonly Rect[], gap = 2): Rect[] {
  const rs = rects
    .map(normRect)
    .filter((r) => r[2] - r[0] > 0.5 && r[3] - r[1] > 0.5)
    .sort((a, b) => b[3] - a[3] || a[0] - b[0]);
  const out: Rect[] = [];
  for (const r of rs) {
    let merged = false;
    for (const o of out) {
      const overlap = Math.min(o[3], r[3]) - Math.max(o[1], r[1]);
      const minH = Math.min(o[3] - o[1], r[3] - r[1]);
      if (overlap > minH * 0.5 && r[0] <= o[2] + gap && r[2] >= o[0] - gap) {
        o[0] = Math.min(o[0], r[0]);
        o[1] = Math.min(o[1], r[1]);
        o[2] = Math.max(o[2], r[2]);
        o[3] = Math.max(o[3], r[3]);
        merged = true;
        break;
      }
    }
    if (!merged) out.push([...r] as Rect);
  }
  return out;
}

/** Greedy word wrap with a width function; explicit newlines are kept. */
export function wrapText(text: string, maxWidth: number, measure: (s: string) => number): string[] {
  const lines: string[] = [];
  for (const para of text.split(/\r?\n/)) {
    const words = para.split(/(\s+)/).filter((w) => w.length);
    let cur = '';
    for (const w of words) {
      if (cur && measure((cur + w).trimEnd()) > maxWidth) {
        lines.push(cur.trimEnd());
        cur = /^\s+$/.test(w) ? '' : w;
      } else cur += w;
      // A single word wider than the box: break it by characters.
      while (cur && measure(cur.trimEnd()) > maxWidth && cur.trimEnd().length > 1) {
        let k = cur.length - 1;
        while (k > 1 && measure(cur.slice(0, k)) > maxWidth) k--;
        lines.push(cur.slice(0, k));
        cur = cur.slice(k);
      }
    }
    lines.push(cur.trimEnd());
  }
  return lines;
}

export function hexToRgb(hex: string): [number, number, number] {
  const m = /^#?([0-9a-f]{6})$/i.exec(hex.trim());
  if (!m) return [0, 0, 0];
  const n = parseInt(m[1], 16);
  return [((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255];
}

export function rgbToHex(rgb: ArrayLike<number> | null | undefined, scale = 255): string {
  if (!rgb || rgb.length < 3) return '#000000';
  const c = (v: number) =>
    Math.max(0, Math.min(255, Math.round((v / scale) * 255)))
      .toString(16)
      .padStart(2, '0');
  return '#' + c(rgb[0]) + c(rgb[1]) + c(rgb[2]);
}

/** Default style per tool. */
export function defaultsFor(kind: AnnotKind): { color: string; opacity: number; width: number } {
  switch (kind) {
    case 'highlight':
      return { color: '#ffd400', opacity: 0.45, width: 0 };
    case 'underline':
      return { color: '#16a34a', opacity: 1, width: 1 };
    case 'strikeout':
      return { color: '#dc2626', opacity: 1, width: 1 };
    case 'note':
      return { color: '#f5c400', opacity: 1, width: 0 };
    case 'freetext':
      return { color: '#111827', opacity: 1, width: 0 };
    case 'stamp':
      return { color: '#16a34a', opacity: 1, width: 2 };
    default:
      return { color: '#dc2626', opacity: 1, width: 2 };
  }
}

export function stampColor(label: string): string {
  return label === 'APPROVED' ? '#16a34a' : label === 'REJECTED' ? '#dc2626' : '#2563eb';
}

/** Distance from point to segment, for line hit-testing. */
export function distToSegment(px: number, py: number, x1: number, y1: number, x2: number, y2: number): number {
  const dx = x2 - x1;
  const dy = y2 - y1;
  const l2 = dx * dx + dy * dy;
  let t = l2 ? ((px - x1) * dx + (py - y1) * dy) / l2 : 0;
  t = Math.max(0, Math.min(1, t));
  const cx = x1 + t * dx;
  const cy = y1 + t * dy;
  return Math.hypot(px - cx, py - cy);
}
