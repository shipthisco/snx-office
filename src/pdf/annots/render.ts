/**
 * SVG drawing of annotations for the on-screen overlay. One <svg> per visible page, laid out in the
 * unrotated page frame with viewBox = page user space size, so zooming only rescales it (no
 * re-render). Pure DOM building: no state.
 */
import { arrowSize, wrapText, NOTE_SIZE, type Annot, type Rect } from './model';

const NS = 'http://www.w3.org/2000/svg';

export function svgEl<K extends keyof SVGElementTagNameMap>(tag: K, attrs: Record<string, string | number> = {}): SVGElementTagNameMap[K] {
  const e = document.createElementNS(NS, tag);
  for (const k in attrs) e.setAttribute(k, String(attrs[k]));
  return e;
}

/** Converts PDF user space to the overlay's top-left based coordinates. */
export interface Space {
  x0: number; // view[0]
  y1: number; // view[3]
}

const X = (s: Space, x: number) => +(x - s.x0).toFixed(2);
const Y = (s: Space, y: number) => +(s.y1 - y).toFixed(2);

function rectAttrs(s: Space, r: Rect): Record<string, number> {
  return { x: X(s, r[0]), y: Y(s, r[3]), width: Math.max(0, +(r[2] - r[0]).toFixed(2)), height: Math.max(0, +(r[3] - r[1]).toFixed(2)) };
}

export function pathD(s: Space, pts: readonly number[]): string {
  if (pts.length < 2) return '';
  let d = `M${X(s, pts[0])} ${Y(s, pts[1])}`;
  if (pts.length === 2) d += `l0.01 0`;
  for (let i = 2; i + 1 < pts.length; i += 2) d += `L${X(s, pts[i])} ${Y(s, pts[i + 1])}`;
  return d;
}

/** Arrow head as an open polyline at (x2, y2), coming from (x1, y1). Points in PDF space. */
export function arrowHead(x1: number, y1: number, x2: number, y2: number, width: number): number[] {
  const len = arrowSize(width);
  const ang = Math.atan2(y2 - y1, x2 - x1);
  const a1 = ang + Math.PI - Math.PI / 7;
  const a2 = ang + Math.PI + Math.PI / 7;
  return [x2 + len * Math.cos(a1), y2 + len * Math.sin(a1), x2, y2, x2 + len * Math.cos(a2), y2 + len * Math.sin(a2)];
}

export const NOTE_ICON = 'M2 2h16v12H8l-4 4v-4H2z';

export type Measure = (text: string, size: number) => number;

let measureCtx: CanvasRenderingContext2D | null | undefined;
/** Helvetica-compatible width (Arial shares its metrics), used to wrap free text like the saved file. */
export const measureText: Measure = (text, size) => {
  if (measureCtx === undefined) measureCtx = document.createElement('canvas').getContext('2d');
  if (!measureCtx) return text.length * size * 0.5;
  measureCtx.font = `${size}px Helvetica, Arial, sans-serif`;
  return measureCtx.measureText(text).width;
};

export const FREETEXT_PAD = 2;

/** Build the SVG group for one annotation. */
export function renderAnnot(a: Annot, s: Space, measure: Measure = measureText): SVGGElement {
  const g = svgEl('g', { 'data-annot-id': a.id, class: 'snx-pdf-annot' });
  g.dataset['kind'] = a.kind;
  if (a.pristine && !a.overlayPaint) {
    // pdf.js paints the original; we only provide the hit area.
    g.append(svgEl('rect', { ...rectAttrs(s, a.rect), class: 'snx-pdf-annot-hit' }));
    return g;
  }
  const col = a.color;
  switch (a.kind) {
    case 'highlight': {
      const d = (a.quads ?? []).map((q) => `M${X(s, q[0])} ${Y(s, q[3])}H${X(s, q[2])}V${Y(s, q[1])}H${X(s, q[0])}Z`).join('');
      g.append(svgEl('path', { d, fill: col, 'fill-opacity': a.opacity, class: 'snx-pdf-annot-hl' }));
      break;
    }
    case 'underline':
    case 'strikeout': {
      let d = '';
      let hit = '';
      for (const q of a.quads ?? []) {
        const h = q[3] - q[1];
        const y = a.kind === 'underline' ? q[1] + h * 0.08 : q[1] + h * 0.45;
        d += `M${X(s, q[0])} ${Y(s, y)}H${X(s, q[2])}`;
        hit += `M${X(s, q[0])} ${Y(s, q[3])}H${X(s, q[2])}V${Y(s, q[1])}H${X(s, q[0])}Z`;
      }
      const sw = Math.max(0.8, ((a.quads?.[0]?.[3] ?? 10) - (a.quads?.[0]?.[1] ?? 0)) * 0.07);
      g.append(svgEl('path', { d: hit, class: 'snx-pdf-annot-hit' }));
      g.append(svgEl('path', { d, stroke: col, 'stroke-width': sw.toFixed(2), 'stroke-opacity': a.opacity, fill: 'none' }));
      break;
    }
    case 'ink': {
      for (const p of a.paths ?? []) {
        const d = pathD(s, p);
        g.append(svgEl('path', { d, class: 'snx-pdf-annot-hitline', 'stroke-width': a.width + 6 }));
        g.append(svgEl('path', { d, stroke: col, 'stroke-width': a.width, 'stroke-opacity': a.opacity, fill: 'none', 'stroke-linecap': 'round', 'stroke-linejoin': 'round' }));
      }
      break;
    }
    case 'rect':
    case 'ellipse': {
      const r = a.rect;
      const inset = a.width / 2;
      const ir: Rect = [r[0] + inset, r[1] + inset, r[2] - inset, r[3] - inset];
      const style = { stroke: col, 'stroke-width': a.width, 'stroke-opacity': a.opacity, fill: a.fill ?? 'none', 'fill-opacity': a.opacity };
      g.append(svgEl('rect', { ...rectAttrs(s, r), class: 'snx-pdf-annot-hit' }));
      if (a.kind === 'rect') g.append(svgEl('rect', { ...rectAttrs(s, ir), ...style }));
      else {
        const ra = rectAttrs(s, ir);
        g.append(svgEl('ellipse', { cx: ra.x + ra.width / 2, cy: ra.y + ra.height / 2, rx: Math.max(0, ra.width / 2), ry: Math.max(0, ra.height / 2), ...style }));
      }
      break;
    }
    case 'line':
    case 'arrow': {
      const [x1, y1, x2, y2] = a.line ?? [a.rect[0], a.rect[1], a.rect[2], a.rect[3]];
      const base = { stroke: col, 'stroke-width': a.width, 'stroke-opacity': a.opacity, fill: 'none', 'stroke-linecap': 'round', 'stroke-linejoin': 'round' };
      g.append(svgEl('line', { x1: X(s, x1), y1: Y(s, y1), x2: X(s, x2), y2: Y(s, y2), class: 'snx-pdf-annot-hitline', 'stroke-width': a.width + 6 }));
      g.append(svgEl('line', { x1: X(s, x1), y1: Y(s, y1), x2: X(s, x2), y2: Y(s, y2), ...base }));
      if (a.kind === 'arrow') g.append(svgEl('path', { d: pathD(s, arrowHead(x1, y1, x2, y2, a.width)), ...base }));
      break;
    }
    case 'freetext': {
      const r = a.rect;
      const size = a.fontSize ?? 12;
      g.append(svgEl('rect', { ...rectAttrs(s, r), class: 'snx-pdf-annot-hit' }));
      const text = svgEl('text', { x: X(s, r[0] + FREETEXT_PAD), y: Y(s, r[3] - FREETEXT_PAD), 'font-size': size, fill: col, 'fill-opacity': a.opacity, class: 'snx-pdf-annot-text' });
      const lines = wrapText(a.contents, r[2] - r[0] - FREETEXT_PAD * 2, (t) => measure(t, size));
      lines.forEach((ln, i) => {
        const ts = svgEl('tspan', { x: X(s, r[0] + FREETEXT_PAD), dy: i === 0 ? size * 0.9 : size * 1.2 });
        ts.textContent = ln || ' ';
        text.append(ts);
      });
      g.append(text);
      break;
    }
    case 'note': {
      const r = a.rect;
      const k = (r[2] - r[0]) / NOTE_SIZE;
      const icon = svgEl('path', {
        d: NOTE_ICON,
        transform: `translate(${X(s, r[0])} ${Y(s, r[3])}) scale(${k.toFixed(3)})`,
        fill: col,
        stroke: '#444',
        'stroke-width': 1,
        'stroke-linejoin': 'round',
      });
      g.append(svgEl('rect', { ...rectAttrs(s, r), class: 'snx-pdf-annot-hit' }), icon);
      break;
    }
    case 'stamp': {
      const r = a.rect;
      const ra = rectAttrs(s, r);
      const w = a.width || 2;
      g.append(svgEl('rect', { ...rectAttrs(s, r), class: 'snx-pdf-annot-hit' }));
      g.append(
        svgEl('rect', {
          x: ra.x + w / 2,
          y: ra.y + w / 2,
          width: Math.max(0, ra.width - w),
          height: Math.max(0, ra.height - w),
          rx: 4,
          fill: 'none',
          stroke: col,
          'stroke-width': w,
          'stroke-opacity': a.opacity,
        })
      );
      const label = a.label ?? '';
      const size = stampFontSize(label, r);
      const t = svgEl('text', {
        x: ra.x + ra.width / 2,
        y: ra.y + ra.height / 2 + size * 0.35,
        'text-anchor': 'middle',
        'font-size': size.toFixed(2),
        'font-weight': 'bold',
        fill: col,
        'fill-opacity': a.opacity,
        class: 'snx-pdf-annot-text',
      });
      t.textContent = label;
      g.append(t);
      break;
    }
  }
  return g;
}

/** Font size that fits a stamp label in its box (Helvetica-Bold ~0.72 em per capital). */
export function stampFontSize(label: string, r: Rect): number {
  const w = r[2] - r[0];
  const h = r[3] - r[1];
  return Math.max(4, Math.min(h * 0.6, (w * 0.82) / Math.max(1, label.length * 0.72)));
}

export const HANDLES = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'] as const;
export type Handle = (typeof HANDLES)[number];

/** Selection frame plus resize handles; `unit` = PDF units per CSS px (handles stay 8 px on screen). */
export function renderSelection(a: Annot, s: Space, unit: number, resizable: boolean): SVGGElement {
  const g = svgEl('g', { class: 'snx-pdf-annot-sel', 'data-sel-for': a.id });
  const pad = 2 * unit;
  const r: Rect = [a.rect[0] - pad, a.rect[1] - pad, a.rect[2] + pad, a.rect[3] + pad];
  g.append(svgEl('rect', { ...rectAttrs(s, r), class: 'snx-pdf-annot-frame', 'stroke-width': unit, 'stroke-dasharray': `${4 * unit} ${3 * unit}` }));
  if (!resizable) return g;
  const hs = 8 * unit;
  const cx = (r[0] + r[2]) / 2;
  const cy = (r[1] + r[3]) / 2;
  const pos: Record<Handle, [number, number]> = {
    nw: [r[0], r[3]],
    n: [cx, r[3]],
    ne: [r[2], r[3]],
    e: [r[2], cy],
    se: [r[2], r[1]],
    s: [cx, r[1]],
    sw: [r[0], r[1]],
    w: [r[0], cy],
  };
  for (const hnd of HANDLES) {
    const [x, y] = pos[hnd];
    const e = svgEl('rect', { x: X(s, x) - hs / 2, y: Y(s, y) - hs / 2, width: hs, height: hs, class: 'snx-pdf-annot-handle', 'stroke-width': unit });
    e.dataset['handle'] = hnd;
    e.dataset['testid'] = 'pdf-annot-handle-' + hnd;
    g.append(e);
  }
  return g;
}

/** New bounds when dragging `handle` by (dx, dy) PDF units; keeps a minimum size. */
export function resizeRect(r: Rect, handle: Handle, dx: number, dy: number, min = 4): Rect {
  let [l, b, rr, t] = r;
  if (handle.includes('w')) l = Math.min(l + dx, rr - min);
  if (handle.includes('e')) rr = Math.max(rr + dx, l + min);
  if (handle.includes('n')) t = Math.max(t + dy, b + min);
  if (handle.includes('s')) b = Math.min(b + dy, t - min);
  return [l, b, rr, t];
}
