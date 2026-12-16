/**
 * Overlay canvas: row/column headers, the select-all corner, frozen-pane dividers, the selection and
 * resize guides. It is redrawn on every scroll or selection change; the cell canvas is not touched
 * when only the selection moves.
 */
import { colName, MAX_COL, MAX_ROW, type Range } from '../model';
import type { Pane, PaintEnv } from './paint';
import { colX, rowY } from './paint';
import type { Selection } from './selection';

export interface Geometry {
  dpr: number;
  zoom: number;
  scale: number;
  /** Canvas size in device px. */
  devW: number;
  devH: number;
  /** Header sizes in device px. */
  hdrW: number;
  hdrH: number;
  /** Frozen rows/cols and their extent in device px. */
  fr: number;
  fc: number;
  frzW: number;
  frzH: number;
  /** Scroll position of the main pane in device px. */
  sx: number;
  sy: number;
  tl: Pane;
  top: Pane;
  left: Pane;
  main: Pane;
}

export interface OverlayTheme {
  headerBg: string;
  headerText: string;
  headerLine: string;
  headerSel: string;
  headerSelText: string;
  headerFull: string;
  accent: string;
  selFill: string;
  font: string;
}

export const DEFAULT_OVERLAY_THEME: OverlayTheme = {
  headerBg: '#f8f9fa',
  headerText: '#444746',
  headerLine: '#c4c7c5',
  headerSel: '#d3e3fd',
  headerSelText: '#0b57d0',
  headerFull: '#0b57d0',
  accent: '#1a73e8',
  selFill: 'rgba(26, 115, 232, 0.12)',
  font: 'system-ui, -apple-system, "Segoe UI", Roboto, sans-serif',
};

export function panesOf(g: Geometry): Pane[] {
  return [g.tl, g.top, g.left, g.main];
}

/** Which selected rows/cols (by range) intersect an index, for header highlights. */
function axisState(sel: Selection, i: number, rowAxis: boolean): 0 | 1 | 2 {
  let st: 0 | 1 | 2 = 0;
  for (const r of sel.ranges) {
    if (rowAxis ? i >= r.r1 && i <= r.r2 : i >= r.c1 && i <= r.c2) {
      const full = rowAxis ? r.c1 === 0 && r.c2 === MAX_COL : r.r1 === 0 && r.r2 === MAX_ROW;
      if (full) return 2;
      st = 1;
    }
  }
  return st;
}

const labelCache: string[] = [];
function colLabel(c: number): string {
  return (labelCache[c] ??= colName(c));
}

export function drawHeaders(ctx: CanvasRenderingContext2D, env: PaintEnv, g: Geometry, sel: Selection, th: OverlayTheme): void {
  const { dpr, scale } = g;
  const one = Math.max(1, Math.round(dpr));
  ctx.textBaseline = 'middle';
  ctx.textAlign = 'center';
  ctx.font = `${(11 * scale).toFixed(1)}px ${th.font}`;
  // Column header band.
  ctx.fillStyle = th.headerBg;
  ctx.fillRect(0, 0, g.devW, g.hdrH);
  ctx.fillRect(0, 0, g.hdrW, g.devH);
  for (const p of [g.tl, g.top]) {
    if (p.w <= 0) continue;
    ctx.save();
    ctx.beginPath();
    ctx.rect(p.x, 0, p.w, g.hdrH);
    ctx.clip();
    const c1 = Math.max(p.cMin, env.cols.indexAt((p.x - p.ox) / scale));
    const c2 = Math.min(p.cMax, env.cols.indexAt((p.x + p.w - p.ox) / scale));
    for (let c = c1; c <= c2; c++) {
      const x = colX(env, p, c);
      const xr = colX(env, p, c + 1);
      if (xr <= x) {
        // Hidden column(s): a double line marks them.
        ctx.fillStyle = th.headerLine;
        ctx.fillRect(x - 2 * one, 0, one, g.hdrH);
        continue;
      }
      const st = axisState(sel, c, false);
      if (st) {
        ctx.fillStyle = st === 2 ? th.headerFull : th.headerSel;
        ctx.fillRect(x, 0, xr - x, g.hdrH);
        ctx.fillStyle = th.accent;
        ctx.fillRect(x, g.hdrH - 2 * one, xr - x, 2 * one);
      }
      ctx.fillStyle = th.headerLine;
      ctx.fillRect(xr - one, 0, one, g.hdrH);
      ctx.fillStyle = st === 2 ? '#ffffff' : st ? th.headerSelText : th.headerText;
      if (xr - x > 6 * dpr) ctx.fillText(colLabel(c), (x + xr) / 2, g.hdrH / 2 + one);
    }
    ctx.restore();
  }
  // Row header band.
  for (const p of [g.tl, g.left]) {
    if (p.h <= 0) continue;
    ctx.save();
    ctx.beginPath();
    ctx.rect(0, p.y, g.hdrW, p.h);
    ctx.clip();
    const r1 = Math.max(p.rMin, env.rows.indexAt((p.y - p.oy) / scale));
    const r2 = Math.min(p.rMax, env.rows.indexAt((p.y + p.h - p.oy) / scale));
    for (let r = r1; r <= r2; r++) {
      const y = rowY(env, p, r);
      const yb = rowY(env, p, r + 1);
      if (yb <= y) {
        ctx.fillStyle = th.headerLine;
        ctx.fillRect(0, y - 2 * one, g.hdrW, one);
        continue;
      }
      const st = axisState(sel, r, true);
      if (st) {
        ctx.fillStyle = st === 2 ? th.headerFull : th.headerSel;
        ctx.fillRect(0, y, g.hdrW, yb - y);
        ctx.fillStyle = th.accent;
        ctx.fillRect(g.hdrW - 2 * one, y, 2 * one, yb - y);
      }
      ctx.fillStyle = th.headerLine;
      ctx.fillRect(0, yb - one, g.hdrW, one);
      ctx.fillStyle = st === 2 ? '#ffffff' : st ? th.headerSelText : th.headerText;
      if (yb - y > 6 * dpr) ctx.fillText(String(r + 1), g.hdrW / 2, (y + yb) / 2 + one);
    }
    ctx.restore();
  }
  // Header edges + corner (select-all triangle).
  ctx.fillStyle = th.headerLine;
  ctx.fillRect(0, g.hdrH - one, g.devW, one);
  ctx.fillRect(g.hdrW - one, 0, one, g.devH);
  ctx.fillStyle = th.headerBg;
  ctx.fillRect(0, 0, g.hdrW - one, g.hdrH - one);
  ctx.fillStyle = th.headerLine;
  const t = Math.round(Math.min(g.hdrW, g.hdrH) * 0.55);
  ctx.beginPath();
  ctx.moveTo(g.hdrW - 3 * one, g.hdrH - 3 * one);
  ctx.lineTo(g.hdrW - 3 * one - t, g.hdrH - 3 * one);
  ctx.lineTo(g.hdrW - 3 * one, g.hdrH - 3 * one - t);
  ctx.closePath();
  ctx.fill();
  // Frozen dividers.
  ctx.fillStyle = '#9aa0a6';
  if (g.fc > 0) ctx.fillRect(g.hdrW + g.frzW - one, 0, one, g.devH);
  if (g.fr > 0) ctx.fillRect(0, g.hdrH + g.frzH - one, g.devW, one);
  ctx.textAlign = 'left';
}

function clampX(v: number, g: Geometry): number {
  return Math.max(-16, Math.min(g.devW + 16, v));
}
function clampY(v: number, g: Geometry): number {
  return Math.max(-16, Math.min(g.devH + 16, v));
}

/** Device rect of a range in a pane (clamped to the canvas, may be off-screen). */
export function rangeRect(env: PaintEnv, g: Geometry, p: Pane, r: Range): { x: number; y: number; w: number; h: number } {
  const x1 = clampX(colX(env, p, r.c1), g);
  const x2 = clampX(colX(env, p, r.c2 + 1), g);
  const y1 = clampY(rowY(env, p, r.r1), g);
  const y2 = clampY(rowY(env, p, r.r2 + 1), g);
  return { x: x1, y: y1, w: x2 - x1, h: y2 - y1 };
}

function paneRows(p: Pane, r: Range): boolean {
  return r.r2 >= p.rMin && r.r1 <= p.rMax && r.c2 >= p.cMin && r.c1 <= p.cMax;
}

export function drawSelection(
  ctx: CanvasRenderingContext2D, env: PaintEnv, g: Geometry, sel: Selection, th: OverlayTheme,
  opts: { activeRange: Range; fillHandle: boolean; extra?: { range: Range; color: string; dashed?: boolean }[] }
): void {
  const one = Math.max(1, Math.round(g.dpr));
  const bw = 2 * one;
  const last = sel.ranges[sel.ranges.length - 1]!;
  const single = sel.ranges.length === 1;
  for (const p of panesOf(g)) {
    if (p.w <= 0 || p.h <= 0) continue;
    ctx.save();
    ctx.beginPath();
    ctx.rect(p.x, p.y, p.w, p.h);
    ctx.clip();
    // Shaded ranges with a hole at the active cell.
    const a = rangeRect(env, g, p, opts.activeRange);
    ctx.beginPath();
    let any = false;
    for (const r of sel.ranges) {
      if (!paneRows(p, r)) continue;
      const rc = rangeRect(env, g, p, r);
      ctx.rect(rc.x, rc.y, rc.w - one, rc.h - one);
      any = true;
    }
    if (any) {
      ctx.rect(a.x, a.y, a.w - one, a.h - one);
      ctx.fillStyle = th.selFill;
      ctx.fill('evenodd');
    }
    ctx.fillStyle = th.accent;
    if (single && paneRows(p, last)) {
      const rc = rangeRect(env, g, p, last);
      strokeBox(ctx, rc.x - one, rc.y - one, rc.w, rc.h, bw);
      if (opts.fillHandle) {
        const hs = 6 * one;
        const hx = rc.x + rc.w - one - hs / 2 - one;
        const hy = rc.y + rc.h - one - hs / 2 - one;
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(hx - one, hy - one, hs + 2 * one, hs + 2 * one);
        ctx.fillStyle = th.accent;
        ctx.fillRect(hx, hy, hs, hs);
      }
    } else if (paneRows(p, opts.activeRange)) {
      strokeBox(ctx, a.x - one, a.y - one, a.w, a.h, bw);
    }
    for (const e of opts.extra ?? []) {
      if (!paneRows(p, e.range)) continue;
      const rc = rangeRect(env, g, p, e.range);
      ctx.fillStyle = e.color;
      if (e.dashed) dashedBox(ctx, rc.x - one, rc.y - one, rc.w, rc.h, one * 2, one * 4);
      else strokeBox(ctx, rc.x - one, rc.y - one, rc.w, rc.h, one * 2);
    }
    ctx.restore();
  }
}

function strokeBox(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, t: number): void {
  ctx.fillRect(x, y, w + t / 2, t);
  ctx.fillRect(x, y + h - t / 2, w + t / 2, t);
  ctx.fillRect(x, y, t, h + t / 2);
  ctx.fillRect(x + w - t / 2, y, t, h + t / 2);
}

function dashedBox(ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, t: number, dash: number): void {
  for (let i = 0; i < w; i += dash * 2) {
    ctx.fillRect(x + i, y, Math.min(dash, w - i), t);
    ctx.fillRect(x + i, y + h - t / 2, Math.min(dash, w - i), t);
  }
  for (let i = 0; i < h; i += dash * 2) {
    ctx.fillRect(x, y + i, t, Math.min(dash, h - i));
    ctx.fillRect(x + w - t / 2, y + i, t, Math.min(dash, h - i));
  }
}
