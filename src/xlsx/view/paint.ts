/**
 * Cell painter: draws one pane region (fills, gridlines, merges, text, borders) onto the grid canvas in
 * device pixels. Positions are integers derived from the axis layouts, so a region painted after a
 * scroll blit matches what a full repaint would produce pixel for pixel.
 */
import type { Range, Sheet } from '../model';
import { T_BLANK } from '../model';
import type { AxisLayout } from './axis';
import { fitGeneral, type CellDisplay, type DisplayCache, type StyleCache, type TextMeasurer, type XfRender } from './cellCache';
import { drawEdge, edgeWidth } from './borders';
import { drawBar, drawIcon, iconWidth, type BarDecoration, type IconDecoration } from './decor';

export type { BarDecoration, IconDecoration };

/** A pane mapped onto the canvas: device rect + origin of index 0 + index limits. */
export interface Pane {
  x: number;
  y: number;
  w: number;
  h: number;
  /** Device x of column c = ox + round(colOffset(c) * scale); same for rows with oy. */
  ox: number;
  oy: number;
  /** Index limits of this pane (frozen panes only show the frozen rows/cols). */
  rMin: number;
  rMax: number;
  cMin: number;
  cMax: number;
}

export interface Rect {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** Extra per-cell look (conditional formatting etc.), supplied by other modules. */
export interface CellDecoration {
  fill?: string;
  color?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** Data bar: start/len as fractions of the cell width (len < 0 grows left of start). */
  bar?: BarDecoration;
  /** Icon-set icon drawn at the left of the cell. */
  icon?: IconDecoration;
  /** Hide the value (data bar / icon set "show icon only"). */
  hideText?: boolean;
}
export type CellDecorator = (row: number, col: number) => CellDecoration | null;

export interface PaintEnv {
  sheet: Sheet;
  rows: AxisLayout;
  cols: AxisLayout;
  /** zoom × devicePixelRatio. */
  scale: number;
  dpr: number;
  styles: StyleCache;
  display: DisplayCache;
  measure: TextMeasurer;
  showGrid: boolean;
  gridColor: string;
  /** row * 16384 + col of cells with comments. */
  commentKeys: Set<number> | null;
  decorate: CellDecorator | null;
}

/** Max columns scanned beyond the painted range for text that overflows into it. */
const OVERFLOW_SCAN = 48;

export function colX(env: PaintEnv, p: Pane, c: number): number {
  return p.ox + Math.round(env.cols.offset(c) * env.scale);
}
export function rowY(env: PaintEnv, p: Pane, r: number): number {
  return p.oy + Math.round(env.rows.offset(r) * env.scale);
}

/** Visible index range of a pane intersected with a device-space clip rect, or null. */
export function paneRange(env: PaintEnv, p: Pane, clip: Rect): Range | null {
  const x1 = Math.max(clip.x, p.x);
  const y1 = Math.max(clip.y, p.y);
  const x2 = Math.min(clip.x + clip.w, p.x + p.w);
  const y2 = Math.min(clip.y + clip.h, p.y + p.h);
  if (x2 <= x1 || y2 <= y1 || p.rMax < p.rMin || p.cMax < p.cMin) return null;
  const s = env.scale;
  const r1 = Math.max(p.rMin, env.rows.indexAt((y1 - p.oy) / s));
  const r2 = Math.min(p.rMax, env.rows.indexAt((y2 - 1 - p.oy) / s));
  const c1 = Math.max(p.cMin, env.cols.indexAt((x1 - p.ox) / s));
  const c2 = Math.min(p.cMax, env.cols.indexAt((x2 - 1 - p.ox) / s));
  if (r2 < r1 || c2 < c1) return null;
  return { r1, c1, r2, c2 };
}

// Scratch buffers reused across paints (no per-frame allocation for typical viewports).
let xsBuf = new Int32Array(256);
let ysBuf = new Int32Array(256);

export function paintPane(ctx: CanvasRenderingContext2D, env: PaintEnv, p: Pane, clip: Rect): void {
  const range = paneRange(env, p, clip);
  const cx = Math.max(clip.x, p.x);
  const cy = Math.max(clip.y, p.y);
  const cw = Math.min(clip.x + clip.w, p.x + p.w) - cx;
  const ch = Math.min(clip.y + clip.h, p.y + p.h) - cy;
  if (cw <= 0 || ch <= 0) return;
  ctx.save();
  ctx.beginPath();
  ctx.rect(cx, cy, cw, ch);
  ctx.clip();
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(cx, cy, cw, ch);
  if (range) paintCells(ctx, env, p, range, { x: cx, y: cy, w: cw, h: ch });
  ctx.restore();
}

function paintCells(ctx: CanvasRenderingContext2D, env: PaintEnv, p: Pane, rg: Range, clip: Rect): void {
  const { sheet, styles, scale } = env;
  const { r1, c1, r2, c2 } = rg;
  const nr = r2 - r1 + 1;
  const nc = c2 - c1 + 1;
  // One extra row/col so the far edges and neighbouring borders are known.
  if (xsBuf.length < nc + 2) xsBuf = new Int32Array(nc + 64);
  if (ysBuf.length < nr + 2) ysBuf = new Int32Array(nr + 64);
  const xs = xsBuf;
  const ys = ysBuf;
  for (let i = 0; i <= nc; i++) xs[i] = colX(env, p, c1 + i);
  for (let i = 0; i <= nr; i++) ys[i] = rowY(env, p, r1 + i);

  // Merges touching the region: mark covered cells so the per-cell passes skip them.
  const merges = sheet.merges.size ? sheet.merges.intersecting(rg) : [];
  let covered: Uint8Array | null = null;
  if (merges.length) {
    covered = new Uint8Array(nr * nc);
    for (const m of merges) {
      for (let r = Math.max(m.r1, r1); r <= Math.min(m.r2, r2); r++)
        for (let c = Math.max(m.c1, c1); c <= Math.min(m.c2, c2); c++) covered[(r - r1) * nc + (c - c1)] = 1;
    }
  }

  // 1. Gridlines: one path of 1-device-px rects along the right/bottom pixel of every cell.
  if (env.showGrid) {
    ctx.beginPath();
    for (let i = 0; i < nc; i++) if (xs[i + 1]! > xs[i]!) ctx.rect(xs[i + 1]! - 1, clip.y, 1, clip.h);
    for (let i = 0; i < nr; i++) if (ys[i + 1]! > ys[i]!) ctx.rect(clip.x, ys[i + 1]! - 1, clip.w, 1);
    ctx.fillStyle = env.gridColor;
    ctx.fill();
  }

  // 2. Fills (cover the cell's gridline pixels, as Excel does).
  let lastFill = '';
  const decorate = env.decorate;
  for (let ri = 0; ri < nr; ri++) {
    const y = ys[ri]!;
    const h = ys[ri + 1]! - y;
    if (h <= 0) continue;
    const r = r1 + ri;
    for (let ci = 0; ci < nc; ci++) {
      const w = xs[ci + 1]! - xs[ci]!;
      if (w <= 0 || (covered && covered[ri * nc + ci])) continue;
      const c = c1 + ci;
      const xf = sheet.getStyle(r, c);
      let fill = xf ? styles.get(xf).fill : null;
      const deco = decorate ? decorate(r, c) : null;
      if (deco?.fill) fill = deco.fill;
      if (fill) {
        if (fill !== lastFill) ctx.fillStyle = lastFill = fill;
        ctx.fillRect(xs[ci]!, y, w, h);
      }
      if (deco?.bar) {
        drawBar(ctx, deco.bar, xs[ci]!, y, w, h, env.scale);
        lastFill = '';
      }
    }
  }

  // 3. Merged areas: one fill over the whole (possibly off-screen) rectangle, hiding inner gridlines.
  for (const m of merges) {
    const x = colX(env, p, m.c1);
    const y = rowY(env, p, m.r1);
    const w = colX(env, p, m.c2 + 1) - x;
    const h = rowY(env, p, m.r2 + 1) - y;
    if (w <= 0 || h <= 0) continue;
    const xf = sheet.getStyle(m.r1, m.c1);
    const fill = (decorate?.(m.r1, m.c1)?.fill) ?? (xf ? styles.get(xf).fill : null);
    ctx.fillStyle = fill ?? '#ffffff';
    if (fill) ctx.fillRect(x, y, w, h);
    else ctx.fillRect(x, y, w - 1, h - 1);
  }

  // 4. Text.
  ctx.textBaseline = 'alphabetic';
  for (let ri = 0; ri < nr; ri++) {
    const y = ys[ri]!;
    const h = ys[ri + 1]! - y;
    if (h <= 0) continue;
    paintRowText(ctx, env, p, r1 + ri, y, h, c1, c2, xs, covered ? covered.subarray(ri * nc, ri * nc + nc) : null);
  }
  for (const m of merges) paintMergeText(ctx, env, p, m);

  // 5. Borders (cells one past the region contribute their left/top edges).
  for (let ri = 0; ri <= nr; ri++) {
    const r = r1 + ri;
    if (r > p.rMax + 1) break;
    const y = ys[ri]!;
    const yb = ri < nr ? ys[ri + 1]! : rowY(env, p, r + 1);
    if (yb <= y) continue;
    for (let ci = 0; ci <= nc; ci++) {
      const c = c1 + ci;
      if (ri < nr && ci < nc && covered && covered[ri * nc + ci]) continue;
      const xf = sheet.getStyle(r, c);
      if (!xf) continue;
      const x = xs[ci]!;
      const xr = ci < nc ? xs[ci + 1]! : colX(env, p, c + 1);
      if (xr <= x) continue;
      const st = styles.get(xf);
      if (!st.hasBorder) continue;
      if (sheet.merges.size && sheet.merges.find(r, c)) continue;
      drawCellBorders(ctx, env, st, x, y, xr, yb);
    }
  }
  for (const m of merges) paintMergeBorders(ctx, env, p, m);

  // 6. Comment indicators.
  if (env.commentKeys && env.commentKeys.size) {
    ctx.fillStyle = '#d32f2f';
    const t = Math.max(4, Math.round(5 * scale));
    for (let ri = 0; ri < nr; ri++) {
      for (let ci = 0; ci < nc; ci++) {
        if (!env.commentKeys.has((r1 + ri) * 16384 + c1 + ci)) continue;
        const xr = xs[ci + 1]! - 1;
        const y = ys[ri]!;
        ctx.beginPath();
        ctx.moveTo(xr - t, y);
        ctx.lineTo(xr, y);
        ctx.lineTo(xr, y + t);
        ctx.closePath();
        ctx.fill();
      }
    }
  }
}

function drawCellBorders(ctx: CanvasRenderingContext2D, env: PaintEnv, st: XfRender, x: number, y: number, xr: number, yb: number): void {
  const dpr = env.dpr;
  // Edges sit on the gridline pixel: left edge on x-1, right on xr-1, top on y-1, bottom on yb-1.
  if (st.top) drawEdge(ctx, st.top, x - 1, y - 1, xr - 1, y - 1, dpr);
  if (st.bottom) drawEdge(ctx, st.bottom, x - 1, yb - 1, xr - 1, yb - 1, dpr);
  if (st.left) drawEdge(ctx, st.left, x - 1, y - 1, x - 1, yb - 1, dpr);
  if (st.right) drawEdge(ctx, st.right, xr - 1, y - 1, xr - 1, yb - 1, dpr);
  if (st.diagDown || st.diagUp) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(x, y, xr - x, yb - y);
    ctx.clip();
    for (const [e, up] of [[st.diagDown, false], [st.diagUp, true]] as const) {
      if (!e) continue;
      ctx.strokeStyle = e.color;
      ctx.lineWidth = edgeWidth(e.style, dpr);
      ctx.beginPath();
      if (up) {
        ctx.moveTo(x, yb);
        ctx.lineTo(xr, y);
      } else {
        ctx.moveTo(x, y);
        ctx.lineTo(xr, yb);
      }
      ctx.stroke();
    }
    ctx.restore();
  }
}

function paintMergeBorders(ctx: CanvasRenderingContext2D, env: PaintEnv, p: Pane, m: Range): void {
  const { sheet, styles, dpr } = env;
  const tl = styles.get(sheet.getStyle(m.r1, m.c1));
  const x1 = colX(env, p, m.c1);
  const x2 = colX(env, p, m.c2 + 1);
  const y1 = rowY(env, p, m.r1);
  const y2 = rowY(env, p, m.r2 + 1);
  if (x2 <= x1 || y2 <= y1) return;
  // Each perimeter cell may carry its own edge; fall back to the top-left cell's.
  const edgeAt = (r: number, c: number, side: 'top' | 'bottom' | 'left' | 'right') => {
    const xf = sheet.getStyle(r, c);
    return (xf ? styles.get(xf)[side] : null) ?? tl[side];
  };
  const visC1 = Math.max(m.c1, env.cols.indexAt((p.x - p.ox) / env.scale));
  const visC2 = Math.min(m.c2, env.cols.indexAt((p.x + p.w - p.ox) / env.scale));
  for (let c = visC1; c <= visC2; c++) {
    const a = colX(env, p, c) - 1;
    const b = colX(env, p, c + 1) - 1;
    if (b <= a) continue;
    const t = edgeAt(m.r1, c, 'top');
    if (t) drawEdge(ctx, t, a, y1 - 1, b, y1 - 1, dpr);
    const bo = edgeAt(m.r2, c, 'bottom');
    if (bo) drawEdge(ctx, bo, a, y2 - 1, b, y2 - 1, dpr);
  }
  const visR1 = Math.max(m.r1, env.rows.indexAt((p.y - p.oy) / env.scale));
  const visR2 = Math.min(m.r2, env.rows.indexAt((p.y + p.h - p.oy) / env.scale));
  for (let r = visR1; r <= visR2; r++) {
    const a = rowY(env, p, r) - 1;
    const b = rowY(env, p, r + 1) - 1;
    if (b <= a) continue;
    const l = edgeAt(r, m.c1, 'left');
    if (l) drawEdge(ctx, l, x1 - 1, a, x1 - 1, b, dpr);
    const rt = edgeAt(r, m.c2, 'right');
    if (rt) drawEdge(ctx, rt, x2 - 1, a, x2 - 1, b, dpr);
  }
}

function hasValue(sheet: Sheet, r: number, c: number): boolean {
  return sheet.cells.type(r, c) > T_BLANK;
}

/** Text of one row between c1..c2, plus cells outside that overflow into it. */
function paintRowText(
  ctx: CanvasRenderingContext2D, env: PaintEnv, p: Pane, r: number, y: number, h: number,
  c1: number, c2: number, xs: Int32Array, covered: Uint8Array | null
): void {
  const { sheet, display } = env;
  const cells = sheet.cells;
  if (c1 > cells.maxCol) return;
  // Overflow sources left of the region (nearest non-empty cell) and right of it.
  if (c1 > p.cMin) {
    for (let c = c1 - 1, n = 0; c >= p.cMin && n < OVERFLOW_SCAN; c--, n++) {
      if (hasValue(sheet, r, c)) {
        const d = display.get(r, c);
        if (d.align !== 'right' && !d.numeric) paintCellText(ctx, env, p, r, c, y, h, d, colX(env, p, c), colX(env, p, c + 1));
        break;
      }
    }
  }
  const last = Math.min(c2, cells.maxCol);
  for (let c = c1; c <= last; c++) {
    if (covered && covered[c - c1]) continue;
    if (!hasValue(sheet, r, c)) continue;
    const d = display.get(r, c);
    if (!d.text && !d.rich) continue;
    paintCellText(ctx, env, p, r, c, y, h, d, xs[c - c1]!, xs[c - c1 + 1]!);
  }
  if (c2 < p.cMax && c2 < cells.maxCol) {
    for (let c = c2 + 1, n = 0; c <= Math.min(p.cMax, cells.maxCol) && n < OVERFLOW_SCAN; c++, n++) {
      if (hasValue(sheet, r, c)) {
        const d = display.get(r, c);
        if (d.align !== 'left' && !d.numeric) paintCellText(ctx, env, p, r, c, y, h, d, colX(env, p, c), colX(env, p, c + 1));
        break;
      }
    }
  }
}

function paintMergeText(ctx: CanvasRenderingContext2D, env: PaintEnv, p: Pane, m: Range): void {
  if (!hasValue(env.sheet, m.r1, m.c1)) return;
  const d = env.display.get(m.r1, m.c1);
  if (!d.text) return;
  const x = colX(env, p, m.c1);
  const y = rowY(env, p, m.r1);
  const xr = colX(env, p, m.c2 + 1);
  const yb = rowY(env, p, m.r2 + 1);
  if (xr <= x || yb <= y) return;
  drawText(ctx, env, d, env.styles.get(d.xf), x, y, xr - x, yb - y, x, xr, m.r1, m.c1);
}

/** Lays out the overflow extent of a cell's text and draws it. */
function paintCellText(
  ctx: CanvasRenderingContext2D, env: PaintEnv, p: Pane, r: number, c: number, y: number, h: number,
  d: CellDisplay, x: number, xr: number
): void {
  const st = env.styles.get(d.xf);
  if (st.halign === 'centerContinuous' && !st.wrap) {
    // Center Across Selection: the box spans the following empty cells that are also centerContinuous.
    const { sheet } = env;
    let e = c;
    while (e < p.cMax && e - c < OVERFLOW_SCAN && !hasValue(sheet, r, e + 1) && env.styles.get(sheet.getStyle(r, e + 1)).halign === 'centerContinuous') e++;
    if (e > c) {
      xr = colX(env, p, e + 1);
      eraseGridlines(ctx, env, r, y, h, x, xr, x, x, p);
    }
  }
  const w = xr - x;
  if (w <= 0) return;
  let clipL = x;
  let clipR = xr;
  if (!st.wrap && !d.numeric && !st.shrink && st.rotation === 0 && !d.fill) {
    const tw = textWidth(env, d, st);
    const pad = padPx(env);
    const need = tw + 2 * pad + st.indent * 9 * env.scale;
    if (need > w) {
      const { sheet } = env;
      const merges = sheet.merges.size > 0;
      const free = (cc: number): boolean => !hasValue(sheet, r, cc) && !(merges && sheet.merges.find(r, cc));
      if (d.align === 'left') {
        let e = c;
        while (clipR - clipL < need && e < p.cMax && free(e + 1)) clipR = colX(env, p, ++e + 1);
      } else if (d.align === 'right') {
        let s = c;
        while (clipR - clipL < need && s > p.cMin && free(s - 1)) clipL = colX(env, p, --s);
      } else {
        let e = c;
        let s = c;
        const half = (need - w) / 2;
        while (clipR - xr < half && e < p.cMax && free(e + 1)) clipR = colX(env, p, ++e + 1);
        while (x - clipL < half && s > p.cMin && free(s - 1)) clipL = colX(env, p, --s);
      }
      if (clipL < x || clipR > xr) eraseGridlines(ctx, env, r, y, h, clipL, clipR, x, xr, p);
    }
  }
  drawText(ctx, env, d, st, x, y, w, h, clipL, clipR, r, c);
}

/** Hide the gridlines that overflowing text crosses (only over unfilled cells). */
function eraseGridlines(
  ctx: CanvasRenderingContext2D, env: PaintEnv, r: number, y: number, h: number,
  clipL: number, clipR: number, x: number, xr: number, p: Pane
): void {
  if (!env.showGrid) return;
  const s = env.scale;
  let c = env.cols.indexAt((clipL - p.ox) / s);
  for (let gx = colX(env, p, c + 1); gx < clipR; c++, gx = colX(env, p, c + 1)) {
    if (gx > x && gx <= xr) continue;
    const xf = env.sheet.getStyle(r, c);
    if (xf && env.styles.get(xf).fill) continue;
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(gx - 1, y, 1, h - 1);
  }
}

function padPx(env: PaintEnv): number {
  return Math.round(2 * env.scale);
}

function textWidth(env: PaintEnv, d: CellDisplay, st: XfRender): number {
  if (d.width >= 0) return d.width;
  let w = 0;
  if (d.rich) {
    for (const run of d.rich) {
      const rs = env.styles.runStyle(run, st);
      w += env.measure.width(env.styles.fontFor(rs.prefix, rs.family, rs.sizePt, env.scale), run.text);
    }
  } else {
    w = env.measure.width(env.styles.font(st, env.scale), d.text);
  }
  d.width = w;
  return w;
}

function wrapLines(env: PaintEnv, font: string, text: string, maxW: number): string[] {
  const out: string[] = [];
  for (const para of text.split(/\r\n|\n|\r/)) {
    if (env.measure.width(font, para) <= maxW) {
      out.push(para);
      continue;
    }
    const words = para.split(/(\s+)/);
    let line = '';
    for (const w of words) {
      const next = line + w;
      if (line && env.measure.width(font, next) > maxW) {
        out.push(line.trimEnd());
        line = w.trimStart();
        // Break very long words by characters.
        while (line && env.measure.width(font, line) > maxW && line.length > 1) {
          let k = line.length - 1;
          while (k > 1 && env.measure.width(font, line.slice(0, k)) > maxW) k--;
          out.push(line.slice(0, k));
          line = line.slice(k);
        }
      } else line = next;
    }
    out.push(line);
  }
  return out;
}

/** Draw text of a cell whose box is (x, y, w, h), clipped horizontally to [clipL, clipR). */
function drawText(
  ctx: CanvasRenderingContext2D, env: PaintEnv, d: CellDisplay, st: XfRender,
  x: number, y: number, w: number, h: number, clipL: number, clipR: number, r: number, c: number
): void {
  const s = env.scale;
  const pad = padPx(env);
  const deco = env.decorate?.(r, c) ?? null;
  let sizePt = st.sizePt;
  let prefix = st.fontPrefix;
  if (deco && (deco.bold !== undefined || deco.italic !== undefined)) {
    const it = deco.italic ?? prefix.includes('italic');
    const b = deco.bold ?? prefix.includes('bold');
    prefix = `${it ? 'italic ' : ''}${b ? 'bold ' : ''}`;
  }
  if (deco?.icon) {
    const iw = iconWidth(h, s);
    drawIcon(ctx, deco.icon, x + pad, y, iw, h);
    if (deco.hideText) return;
    if (d.align === 'left') {
      x += iw + pad;
      w -= iw + pad;
    }
  } else if (deco?.hideText) return;
  let font = env.styles.fontFor(prefix, st.family, sizePt, s);
  let text = d.text;
  const avail = w - 2 * pad - st.indent * 9 * s;
  let tw = prefix === st.fontPrefix ? textWidth(env, d, st) : env.measure.width(font, text);
  if (st.shrink && tw > avail && tw > 0) {
    sizePt = Math.max(1, (sizePt * avail) / tw);
    font = env.styles.fontFor(prefix, st.family, sizePt, s);
    tw = env.measure.width(font, text);
  }
  if (d.numeric && !d.fill && tw > avail) {
    // Numbers never overflow: General re-rounds to fit, everything else shows ####.
    const fitted = d.general !== undefined ? fitGeneral(d.general, (t) => env.measure.width(font, t) <= avail) : null;
    if (fitted !== null) text = fitted;
    else {
      const hw = env.measure.width(font, '#');
      text = '#'.repeat(Math.max(1, Math.floor(avail / Math.max(1, hw))));
    }
    tw = env.measure.width(font, text);
  }
  const fontPx = (sizePt * 96 / 72) * s;
  const lineH = Math.round(fontPx * 1.22);
  const lines = st.wrap && !d.rich ? cachedLines(env, d, font, Math.max(1, avail)) : null;
  const nLines = lines ? lines.length : 1;
  const blockH = nLines * lineH;
  let top: number;
  switch (st.valign) {
    case 'top':
      top = y + pad;
      break;
    case 'center':
    case 'distributed':
    case 'justify':
      top = y + (h - 1 - blockH) / 2;
      break;
    default:
      top = y + h - 1 - pad - blockH;
  }
  if (lines) top = Math.max(top, y + pad);
  const ascent = fontPx * 0.78 + (lineH - fontPx) / 2;
  const needClip = clipR - clipL < tw + 2 * pad || nLines > 1 || blockH > h || clipL < x || clipR > x + w || st.rotation !== 0;
  if (needClip) {
    ctx.save();
    ctx.beginPath();
    ctx.rect(clipL, y, clipR - clipL - 1, h - 1);
    ctx.clip();
  }
  ctx.font = font;
  const color = deco?.color ?? d.color;
  ctx.fillStyle = color;
  const indent = st.indent * 9 * s;
  const lineX = (lw: number): number => {
    if (d.align === 'right') return x + w - 1 - pad - lw - (st.halign === 'right' ? indent : 0);
    if (d.align === 'center') return x + (w - lw) / 2;
    return x + pad + indent;
  };
  if (st.rotation !== 0 && st.rotation !== 255) {
    const deg = st.rotation <= 90 ? st.rotation : 90 - st.rotation;
    ctx.translate(x + w / 2, y + h / 2);
    ctx.rotate((-deg * Math.PI) / 180);
    ctx.textAlign = 'center';
    ctx.fillText(text, 0, fontPx * 0.3);
    ctx.textAlign = 'left';
  } else if (d.rich && !lines) {
    let cx = lineX(tw);
    const base = top + ascent;
    for (const run of d.rich) {
      const rs = env.styles.runStyle(run, st);
      const f = env.styles.fontFor(rs.prefix, rs.family, rs.sizePt, s);
      ctx.font = f;
      ctx.fillStyle = rs.color;
      ctx.fillText(run.text, cx, base);
      const rw = env.measure.width(f, run.text);
      if (rs.underline) ctx.fillRect(cx, base + Math.max(1, Math.round(s)), rw, Math.max(1, Math.round(s)));
      if (rs.strike) ctx.fillRect(cx, base - fontPx * 0.3, rw, Math.max(1, Math.round(s)));
      cx += rw;
    }
  } else if (d.fill && !lines) {
    // Accounting-style "*x" fill: text before the fill sticks left, after it right.
    const left = text.slice(0, d.fill.at);
    const right = text.slice(d.fill.at);
    const base = top + ascent;
    ctx.fillText(left, x + pad, base);
    const rw = env.measure.width(font, right);
    ctx.fillText(right, x + w - 1 - pad - rw, base);
    if (d.fill.char.trim()) {
      const lw = env.measure.width(font, left);
      const cw = env.measure.width(font, d.fill.char);
      const n = Math.max(0, Math.floor((w - 2 * pad - lw - rw) / Math.max(1, cw)));
      ctx.fillText(d.fill.char.repeat(n), x + pad + lw, base);
    }
  } else {
    const ls = lines ?? [text];
    for (let i = 0; i < ls.length; i++) {
      const lt = ls[i]!;
      const lw = lines ? env.measure.width(font, lt) : tw;
      const lx = lineX(lw);
      const base = top + i * lineH + ascent;
      if (base - ascent > y + h) break;
      ctx.fillText(lt, lx, base);
      if (deco?.underline ?? st.underline) {
        const t = Math.max(1, Math.round(s * 0.75));
        ctx.fillRect(lx, Math.round(base + 2 * s), lw, t);
        if (st.doubleUnderline) ctx.fillRect(lx, Math.round(base + 2 * s) + 2 * t, lw, t);
      }
      if (deco?.strike ?? st.strike) ctx.fillRect(lx, Math.round(base - fontPx * 0.28), lw, Math.max(1, Math.round(s * 0.75)));
    }
  }
  if (needClip) ctx.restore();
}

function cachedLines(env: PaintEnv, d: CellDisplay, font: string, maxW: number): string[] {
  if (d.lines && d.linesFor === maxW) return d.lines;
  d.lines = wrapLines(env, font, d.text, maxW);
  d.linesFor = maxW;
  return d.lines;
}

/** Preferred width (CSS px at zoom 1) of a cell's content, for autofit. */
export function contentWidth(env: PaintEnv, r: number, c: number): number {
  if (!hasValue(env.sheet, r, c)) return 0;
  const d = env.display.get(r, c);
  const st = env.styles.get(d.xf);
  const w = textWidth(env, d, st);
  return (w + 2 * padPx(env) + st.indent * 9 * env.scale) / env.scale + 1;
}

/** Preferred height (CSS px at zoom 1) of a cell, for row autofit. */
export function contentHeight(env: PaintEnv, r: number, c: number, cellW: number): number {
  const xf = env.sheet.getStyle(r, c);
  const st = env.styles.get(xf);
  let sizePt = st.sizePt;
  const runs = env.sheet.getRich(r, c);
  if (runs) for (const run of runs) if (run.font?.sz !== undefined && run.font.sz > sizePt) sizePt = run.font.sz;
  const fontPx = (sizePt * 96) / 72;
  if (!hasValue(env.sheet, r, c)) return 0;
  let lines = 1;
  if (st.wrap) {
    const d = env.display.get(r, c);
    const font = env.styles.font(st, env.scale);
    lines = wrapLines(env, font, d.text, Math.max(1, cellW * env.scale - 2 * padPx(env))).length;
  }
  // Excel's auto height is ~1.3x the font size per line (11pt -> 15pt = 20px, 36pt -> 47pt)
  return Math.ceil(lines * fontPx * 1.3 + 0.5);
}
