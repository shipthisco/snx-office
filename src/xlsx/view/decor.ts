/**
 * Conditional-format adornments painted inside a cell: data bars and icon-set icons. Pure canvas
 * drawing in device pixels; no allocation beyond a gradient per bar.
 */

export interface BarDecoration {
  /** Axis position as a fraction of the cell width (0 = left edge). */
  start: number;
  /** Bar length as a fraction of the cell width; negative grows left of the axis. */
  len: number;
  color: string;
  negColor?: string;
}

export interface IconDecoration {
  /** OOXML icon set name, e.g. "3TrafficLights1", "5Arrows". */
  set: string;
  /** 0 = lowest bucket. */
  index: number;
  count: number;
}

const RED = '#E0443E';
const YELLOW = '#F4B63F';
const GREEN = '#3FA34D';
const GRAY = '#7F7F7F';
const BLACK = '#3B3B3B';

export function drawBar(ctx: CanvasRenderingContext2D, b: BarDecoration, x: number, y: number, w: number, h: number, scale: number): void {
  const pad = Math.max(1, Math.round(2 * scale));
  const inner = w - 2 * pad;
  if (inner <= 0 || h <= 2 * pad) return;
  const neg = b.len < 0;
  const ax = x + pad + inner * b.start;
  const bw = Math.abs(inner * b.len);
  if (bw < 0.5) return;
  const bx = neg ? ax - bw : ax;
  const by = y + pad;
  const bh = h - 2 * pad - 1;
  const color = neg ? (b.negColor ?? RED) : b.color;
  const g = ctx.createLinearGradient(neg ? bx + bw : bx, 0, neg ? bx : bx + bw, 0);
  g.addColorStop(0, color);
  g.addColorStop(1, '#FFFFFF');
  ctx.fillStyle = g;
  ctx.fillRect(bx, by, bw, bh);
  ctx.strokeStyle = color;
  ctx.lineWidth = Math.max(1, Math.round(scale * 0.75));
  ctx.strokeRect(bx + 0.5, by + 0.5, bw - 1, bh - 1);
  if (b.start > 0) {
    ctx.fillStyle = '#000000';
    for (let yy = by; yy < by + bh; yy += 3 * Math.max(1, Math.round(scale))) ctx.fillRect(Math.round(ax), yy, 1, Math.max(1, Math.round(scale)));
  }
}

/** Icon box width (device px) for a row height. */
export function iconWidth(h: number, scale: number): number {
  return Math.max(6, Math.min(h - 4 * scale, 16 * scale));
}

/** Colour ramp from the lowest to the highest bucket. */
function ramp(n: number, i: number, gray: boolean): string {
  if (gray) return GRAY;
  if (n === 3) return [RED, YELLOW, GREEN][i]!;
  if (n === 4) return [BLACK, RED, YELLOW, GREEN][i]!;
  return [RED, '#EE8A3C', YELLOW, '#9BBB59', GREEN][i]!;
}

export function drawIcon(ctx: CanvasRenderingContext2D, ic: IconDecoration, x: number, y: number, size: number, h: number): void {
  const n = ic.count;
  const i = Math.max(0, Math.min(n - 1, ic.index));
  const cx = x + size / 2;
  const cy = y + h / 2;
  const r = size / 2 - 0.5;
  const set = ic.set;
  ctx.save();
  if (/Arrows/.test(set)) {
    // Direction: highest = up, lowest = down; 5-sets add diagonals.
    const steps = n - 1;
    const angle = (-90 + (180 * (steps - i)) / steps) * (Math.PI / 180);
    ctx.translate(cx, cy);
    ctx.rotate(angle);
    ctx.fillStyle = set.includes('Gray') ? GRAY : n === 3 ? ramp(3, i, false) : ramp(n, i, false);
    ctx.beginPath();
    ctx.moveTo(r, 0);
    ctx.lineTo(0, -r);
    ctx.lineTo(0, -r * 0.45);
    ctx.lineTo(-r, -r * 0.45);
    ctx.lineTo(-r, r * 0.45);
    ctx.lineTo(0, r * 0.45);
    ctx.lineTo(0, r);
    ctx.closePath();
    ctx.fill();
  } else if (/Flags/.test(set)) {
    ctx.fillStyle = BLACK;
    ctx.fillRect(x + size * 0.2, y + h / 2 - r, Math.max(1, size * 0.08), 2 * r);
    ctx.fillStyle = ramp(3, i, false);
    ctx.beginPath();
    ctx.moveTo(x + size * 0.28, cy - r);
    ctx.lineTo(x + size * 0.95, cy - r * 0.45);
    ctx.lineTo(x + size * 0.28, cy + r * 0.1);
    ctx.closePath();
    ctx.fill();
  } else if (/Rating|Quarters|Boxes|Stars/.test(set)) {
    // Filled fraction of a circle / bar group: bucket index out of n - 1.
    const frac = n > 1 ? i / (n - 1) : 1;
    ctx.strokeStyle = GRAY;
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.arc(cx, cy, r, 0, Math.PI * 2);
    ctx.stroke();
    if (frac > 0) {
      ctx.fillStyle = set.includes('Stars') ? YELLOW : '#4472C4';
      ctx.beginPath();
      ctx.moveTo(cx, cy);
      ctx.arc(cx, cy, r, -Math.PI / 2, -Math.PI / 2 + Math.PI * 2 * frac);
      ctx.closePath();
      ctx.fill();
    }
  } else if (/Triangles/.test(set)) {
    ctx.fillStyle = ramp(3, i, false);
    ctx.beginPath();
    if (i === 1) ctx.fillRect(cx - r, cy - r * 0.25, 2 * r, r * 0.5);
    else {
      const up = i === 2 ? -1 : 1;
      ctx.moveTo(cx - r, cy - up * r * 0.6);
      ctx.lineTo(cx + r, cy - up * r * 0.6);
      ctx.lineTo(cx, cy + up * r * 0.6);
      ctx.closePath();
      ctx.fill();
    }
  } else {
    // Traffic lights, signs, symbols, red-to-black: coloured discs.
    ctx.fillStyle = set.includes('RedToBlack') ? ['#000000', '#7F7F7F', '#F2A5A5', RED][i] ?? RED : ramp(n, i, false);
    ctx.beginPath();
    ctx.arc(cx, cy, r, 0, Math.PI * 2);
    ctx.fill();
  }
  ctx.restore();
}
