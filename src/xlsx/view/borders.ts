/**
 * Border edges drawn as crisp device-pixel rectangles. Every OOXML border style is approximated with
 * a width and an on/off dash pattern (in CSS px, scaled by devicePixelRatio).
 */
import type { BorderStyle } from '../model';
import type { EdgeSpec } from './cellCache';

interface EdgeLook {
  /** Width in CSS px. */
  w: number;
  /** Dash pattern in CSS px (on, off, on, off...); empty = solid. */
  dash: number[];
  double?: boolean;
}

const LOOKS: Record<BorderStyle, EdgeLook> = {
  thin: { w: 1, dash: [] },
  medium: { w: 2, dash: [] },
  thick: { w: 3, dash: [] },
  hair: { w: 1, dash: [1, 1] },
  dotted: { w: 1, dash: [1, 1] },
  dashed: { w: 1, dash: [3, 1] },
  dashDot: { w: 1, dash: [3, 1, 1, 1] },
  dashDotDot: { w: 1, dash: [3, 1, 1, 1, 1, 1] },
  mediumDashed: { w: 2, dash: [9, 3] },
  mediumDashDot: { w: 2, dash: [9, 3, 3, 3] },
  mediumDashDotDot: { w: 2, dash: [9, 3, 3, 3, 3, 3] },
  slantDashDot: { w: 2, dash: [11, 1, 5, 1] },
  double: { w: 3, dash: [], double: true },
};

export function edgeWidth(style: BorderStyle, dpr: number): number {
  const look = LOOKS[style] ?? LOOKS.thin;
  return Math.max(1, Math.round(look.w * dpr));
}

/**
 * Draw an edge along the device-pixel line from (x1, y1) to (x2, y2) (horizontal or vertical; the
 * coordinates are the gridline pixel), centred on it and extended at both ends to join corners.
 */
export function drawEdge(ctx: CanvasRenderingContext2D, e: EdgeSpec, x1: number, y1: number, x2: number, y2: number, dpr: number): void {
  const look = LOOKS[e.style] ?? LOOKS.thin;
  const w = Math.max(1, Math.round(look.w * dpr));
  const lo = Math.floor((w - 1) / 2);
  const horizontal = y1 === y2;
  ctx.fillStyle = e.color;
  if (look.double) {
    const t = Math.max(1, Math.round(dpr));
    if (horizontal) {
      ctx.fillRect(x1 - lo, y1 - lo, x2 - x1 + w, t);
      ctx.fillRect(x1 - lo, y1 - lo + w - t, x2 - x1 + w, t);
    } else {
      ctx.fillRect(x1 - lo, y1 - lo, t, y2 - y1 + w);
      ctx.fillRect(x1 - lo + w - t, y1 - lo, t, y2 - y1 + w);
    }
    return;
  }
  if (!look.dash.length) {
    if (horizontal) ctx.fillRect(x1 - lo, y1 - lo, x2 - x1 + w, w);
    else ctx.fillRect(x1 - lo, y1 - lo, w, y2 - y1 + w);
    return;
  }
  const unit = e.style === 'hair' ? 1 : Math.max(1, Math.round(dpr));
  const len = horizontal ? x2 - x1 + 1 : y2 - y1 + 1;
  let pos = 0;
  let k = 0;
  while (pos < len) {
    const seg = look.dash[k % look.dash.length]! * unit;
    if (k % 2 === 0) {
      const l = Math.min(seg, len - pos);
      if (horizontal) ctx.fillRect(x1 + pos, y1 - lo, l, w);
      else ctx.fillRect(x1 - lo, y1 + pos, w, l);
    }
    pos += seg;
    k++;
  }
}
