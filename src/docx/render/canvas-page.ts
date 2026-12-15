/**
 * Paint a laid-out page onto a 2D canvas from layout data (the same fragments the DOM renderer draws), for PDF
 * export and thumbnails. Pure drawing: no DOM text, no reflow — the result matches the screen layout.
 */
import type { Decor, Frag, PageLayout, PlacedLine } from '../layout';
import { NOTE_SEP } from '../layout/paginate';

export interface CanvasPageEnv {
  /** A decoded image for a media path, or null (drawn as a grey box). */
  image(target: string | undefined): CanvasImageSource | null;
  numPages: number;
  sectionPages(section: number): number;
}

type Ctx = CanvasRenderingContext2D;

const DASH: Record<string, number[]> = { dotted: [1, 2], dashed: [4, 3], double: [], solid: [] };

function fieldText(f: Frag, page: PageLayout, env: CanvasPageEnv): string {
  if (!f.pageField) return f.text;
  if (f.pageField === 'PAGE') return String(page.number);
  if (f.pageField === 'NUMPAGES') return String(env.numPages);
  return String(env.sectionPages(page.section));
}

function drawDecor(ctx: Ctx, d: Decor, ox: number, oy: number): void {
  if (d.t === 'rect') {
    ctx.fillStyle = d.fill;
    ctx.fillRect(ox + d.x, oy + d.y, d.w, d.h);
    return;
  }
  if (d.style === 'none' || d.style === 'nil') return;
  ctx.strokeStyle = d.color;
  ctx.lineWidth = Math.max(0.5, d.width);
  ctx.setLineDash(DASH[d.style] ?? []);
  ctx.beginPath();
  ctx.moveTo(ox + d.x1, oy + d.y1);
  ctx.lineTo(ox + d.x2, oy + d.y2);
  ctx.stroke();
  ctx.setLineDash([]);
}

function hline(ctx: Ctx, x: number, y: number, w: number, color: string, width: number, style: string): void {
  ctx.strokeStyle = color;
  ctx.lineWidth = width;
  ctx.setLineDash(DASH[style] ?? []);
  ctx.beginPath();
  ctx.moveTo(x, y);
  ctx.lineTo(x + w, y);
  ctx.stroke();
  if (style === 'double') {
    ctx.beginPath();
    ctx.moveTo(x, y + width * 2);
    ctx.lineTo(x + w, y + width * 2);
    ctx.stroke();
  }
  ctx.setLineDash([]);
}

export function drawText(ctx: Ctx, f: Frag, text: string, x: number, baseline: number): void {
  const r = f.run;
  const font = f.font;
  const y = baseline - f.shift;
  const color = f.rev === 'ins' ? '#1d7a3a' : f.rev === 'del' ? '#b42318' : '#' + (r.color && r.color !== 'auto' ? r.color : '000000');
  const bg = r.highlight ?? (r.shdFill ? '#' + r.shdFill : null);
  if (bg) {
    ctx.fillStyle = bg;
    ctx.fillRect(x, y - font.drawAscent, f.w, font.drawAscent + font.drawDescent);
  }
  ctx.font = font.css;
  ctx.fillStyle = color;
  const c = ctx as Ctx & { wordSpacing?: string; letterSpacing?: string };
  const ws = 'wordSpacing' in c;
  if (ws) {
    c.wordSpacing = f.wordSpacing ? f.wordSpacing + 'px' : '0px';
    c.letterSpacing = f.letterSpacing ? f.letterSpacing + 'px' : '0px';
  }
  if (f.rtl) {
    // Logical-order right-to-left text: anchor it at the fragment's right edge.
    ctx.save();
    ctx.direction = 'rtl';
    ctx.textAlign = 'right';
    ctx.fillText(text, x + f.w, y);
    ctx.restore();
  } else if (font.scale !== 1) {
    ctx.save();
    ctx.translate(x, 0);
    ctx.scale(font.scale, 1);
    ctx.fillText(text, 0, y);
    ctx.restore();
  } else if (!ws && f.wordSpacing) {
    // No canvas word-spacing support: place words one by one.
    let cx = x;
    for (const part of text.split(/( )/)) {
      if (!part) continue;
      if (part !== ' ') ctx.fillText(part, cx, y);
      cx += ctx.measureText(part).width + (part === ' ' ? f.wordSpacing : 0);
    }
  } else ctx.fillText(text, x, y);
  const thick = Math.max(0.6, font.sizePx / 16);
  const underline = r.underline ?? (f.rev === 'ins' || f.href ? 'single' : null);
  if (underline && underline !== 'none') {
    const st = /dot/.test(underline) ? 'dotted' : /dash/i.test(underline) ? 'dashed' : underline === 'double' ? 'double' : 'solid';
    hline(ctx, x, y + Math.max(1.5, font.drawDescent * 0.45), f.w, r.underlineColor ? '#' + r.underlineColor : color, /thick|Heavy/.test(underline) ? thick * 2 : thick, st);
  }
  if (r.strike || r.dstrike || f.rev === 'del') hline(ctx, x, y - font.drawAscent * 0.3, f.w, color, thick, r.dstrike ? 'double' : 'solid');
}

function drawLine(ctx: Ctx, pl: PlacedLine, ox: number, oy: number, page: PageLayout, env: CanvasPageEnv): void {
  const line = pl.line;
  const x0 = ox + pl.x;
  const base = oy + pl.y + line.baseline;
  for (const f of line.frags) {
    switch (f.kind) {
      case 'text':
      case 'field':
      case 'label': {
        const text = fieldText(f, page, env);
        if (text) drawText(ctx, f, text, x0 + f.x, base);
        break;
      }
      case 'tab':
        if (f.leader && f.leader !== 'none' && f.w > 4) {
          const st = f.leader === 'dot' || f.leader === 'middleDot' ? 'dotted' : f.leader === 'hyphen' ? 'dashed' : 'solid';
          hline(ctx, x0 + f.x + 2, base - 1, f.w - 4, '#000', 1, st);
        }
        break;
      case 'image': {
        if (f.float) break;
        const h = f.h ?? 0;
        const img = env.image(f.img?.target);
        if (img) ctx.drawImage(img, x0 + f.x, base - h, f.w, h);
        else {
          ctx.fillStyle = '#e5e7eb';
          ctx.fillRect(x0 + f.x, base - h, f.w, h);
        }
        break;
      }
      default:
        break;
    }
  }
}

/** Paint `page` at `scale` (canvas px per layout px). The canvas must be page.width*scale × page.height*scale. */
export function paintPage(ctx: Ctx, page: PageLayout, env: CanvasPageEnv, scale: number): void {
  ctx.save();
  ctx.setTransform(scale, 0, 0, scale, 0, 0);
  ctx.fillStyle = '#fff';
  ctx.fillRect(0, 0, page.width, page.height);
  ctx.textBaseline = 'alphabetic';
  const floats = (behind: boolean): void => {
    for (const f of page.floats ?? []) {
      if (f.behind !== behind) continue;
      const img = env.image(f.img.target);
      if (img) ctx.drawImage(img, f.x, f.y, f.w, f.h);
      else {
        ctx.fillStyle = '#e5e7eb';
        ctx.fillRect(f.x, f.y, f.w, f.h);
      }
    }
  };
  floats(true);
  for (const part of ['header', 'footer'] as const) {
    const hf = page[part];
    if (!hf) continue;
    for (const d of hf.flow.decor) drawDecor(ctx, d, page.left, hf.y);
    for (const pl of hf.flow.lines) drawLine(ctx, pl, page.left, hf.y, page, env);
  }
  if (page.notes) {
    const y = page.notes.y + NOTE_SEP;
    hline(ctx, page.left, page.notes.y + 7, (page.right - page.left) / 3, '#000', 0.75, 'solid');
    for (const d of page.notes.flow.decor) drawDecor(ctx, d, page.left, y);
    for (const pl of page.notes.flow.lines) drawLine(ctx, pl, page.left, y, page, env);
  }
  for (const d of page.decor) drawDecor(ctx, d, 0, 0);
  for (const pl of page.lines) drawLine(ctx, pl, 0, 0, page, env);
  floats(false);
  ctx.restore();
}
