/**
 * Floating (wp:anchor) pictures: positioning (wp:positionH / wp:positionV relative to the page, margins, column or
 * paragraph, by alignment or offset) and text wrapping. Square/tight/through wrapping narrows the lines of the
 * paragraphs beside the picture on its page; top-and-bottom pushes them below it; wrapNone/behindDoc do not wrap.
 */
import type { ImageInline } from '../model';

const EMU_PER_PX = 9525;

export type WrapKind = 'none' | 'square' | 'tight' | 'through' | 'topAndBottom';

export interface AxisSpec {
  rel: string;
  align?: string;
  /** Offset, px. */
  offset: number;
}

export interface FloatSpec {
  h: AxisSpec;
  v: AxisSpec;
  wrap: WrapKind;
  behind: boolean;
  /** Text distance on each side, px. */
  dist: { t: number; b: number; l: number; r: number };
}

/** A float found while laying out a paragraph or flow; `y` = top of the anchoring paragraph (flow coordinates). */
export interface FloatRef {
  img: ImageInline;
  spec: FloatSpec;
  y: number;
}

/** A float placed on a page (page px). */
export interface PlacedFloat {
  img: ImageInline;
  x: number;
  y: number;
  w: number;
  h: number;
  behind: boolean;
}

/** Area text keeps out of, page px (distances included). `full` = no text beside it (top-and-bottom). */
export interface Exclusion {
  x0: number;
  x1: number;
  y0: number;
  y1: number;
  full: boolean;
}

/** An exclusion relative to a paragraph: y from the paragraph's first line top, x from its column's left edge. */
export interface Band {
  top: number;
  bottom: number;
  left: number;
  right: number;
  full: boolean;
}

const specs = new WeakMap<ImageInline, FloatSpec | null>();

function axis(xml: string, tag: 'wp:positionH' | 'wp:positionV'): AxisSpec {
  const m = new RegExp(`<${tag}\\b([^>]*)>([\\s\\S]*?)</${tag}>`).exec(xml);
  if (!m) return { rel: tag === 'wp:positionH' ? 'column' : 'paragraph', offset: 0 };
  const rel = /relativeFrom="([^"]*)"/.exec(m[1])?.[1] ?? '';
  const align = /<wp:align>([^<]*)<\/wp:align>/.exec(m[2])?.[1]?.trim();
  const off = /<wp:posOffset>([^<]*)<\/wp:posOffset>/.exec(m[2])?.[1];
  return { rel, align, offset: off ? (parseInt(off, 10) || 0) / EMU_PER_PX : 0 };
}

/** Positioning and wrapping of an anchored picture (null for inline pictures). Parsed once per inline. */
export function floatSpec(img: ImageInline): FloatSpec | null {
  if (!img.anchor || !img.xml) return null;
  let s = specs.get(img);
  if (s !== undefined) return s;
  const xml = img.xml;
  const anchorTag = /<wp:anchor\b[^>]*>/.exec(xml)?.[0] ?? '';
  const num = (name: string): number => {
    const v = new RegExp(`\\s${name}="(-?\\d+)"`).exec(anchorTag)?.[1];
    return v ? parseInt(v, 10) / EMU_PER_PX : 0;
  };
  let wrap: WrapKind = 'none';
  if (/<wp:wrapSquare\b/.test(xml)) wrap = 'square';
  else if (/<wp:wrapTight\b/.test(xml)) wrap = 'tight';
  else if (/<wp:wrapThrough\b/.test(xml)) wrap = 'through';
  else if (/<wp:wrapTopAndBottom\b/.test(xml)) wrap = 'topAndBottom';
  s = {
    h: axis(xml, 'wp:positionH'),
    v: axis(xml, 'wp:positionV'),
    wrap,
    behind: /\sbehindDoc="(1|true)"/.test(anchorTag),
    dist: { t: num('distT'), b: num('distB'), l: num('distL'), r: num('distR') },
  };
  specs.set(img, s);
  return s;
}

/** Page geometry needed to resolve positions (page px). */
export interface FloatGeom {
  width: number;
  height: number;
  /** Text area. */
  left: number;
  right: number;
  top: number;
  bottom: number;
  /** Left edge of the column holding the anchor. */
  colLeft: number;
  colRight: number;
}

function along(a: AxisSpec, start: number, end: number, size: number): number {
  switch (a.align) {
    case 'left':
    case 'top':
    case 'inside':
      return start;
    case 'right':
    case 'bottom':
    case 'outside':
      return end - size;
    case 'center':
      return start + (end - start - size) / 2;
    default:
      return start + a.offset;
  }
}

/** Place a float on its page. `anchorY` = top of the anchoring paragraph, page px. */
export function placeFloat(ref: FloatRef, g: FloatGeom, anchorY: number): PlacedFloat {
  const { spec, img } = ref;
  const w = img.cx / EMU_PER_PX;
  const h = img.cy / EMU_PER_PX;
  let x0 = g.left;
  let x1 = g.right;
  switch (spec.h.rel) {
    case 'page':
      x0 = 0;
      x1 = g.width;
      break;
    case 'leftMargin':
    case 'insideMargin':
      x0 = 0;
      x1 = g.left;
      break;
    case 'rightMargin':
    case 'outsideMargin':
      x0 = g.right;
      x1 = g.width;
      break;
    case 'column':
    case 'character':
      x0 = g.colLeft;
      x1 = g.colRight;
      break;
    default:
      break;
  }
  let y0 = anchorY;
  let y1 = anchorY;
  switch (spec.v.rel) {
    case 'page':
      y0 = 0;
      y1 = g.height;
      break;
    case 'margin':
      y0 = g.top;
      y1 = g.bottom;
      break;
    case 'topMargin':
      y0 = 0;
      y1 = g.top;
      break;
    case 'bottomMargin':
      y0 = g.bottom;
      y1 = g.height;
      break;
    default:
      // paragraph / line: offsets from the paragraph top; alignment is not defined there (Word uses the top).
      break;
  }
  const x = along(spec.h, x0, x1, w);
  let y = spec.v.rel === 'paragraph' || spec.v.rel === 'line' || !spec.v.rel ? anchorY + spec.v.offset : along(spec.v, y0, y1, h);
  y = Math.max(0, Math.min(g.height - h, y));
  return { img, x, y, w, h, behind: spec.behind };
}

/** The area a placed float keeps text out of, or null when text does not wrap around it. */
export function exclusionOf(f: PlacedFloat, spec: FloatSpec): Exclusion | null {
  if (spec.wrap === 'none' || spec.behind) return null;
  const d = spec.dist;
  return { x0: f.x - d.l, x1: f.x + f.w + d.r, y0: f.y - d.t, y1: f.y + f.h + d.b, full: spec.wrap === 'topAndBottom' };
}

/** Exclusions relative to a paragraph whose first line top is at page y `top` in a column starting at `colLeft`. */
export function bandsFor(ex: Exclusion[], top: number, colLeft: number): Band[] {
  const out: Band[] = [];
  for (const e of ex) {
    if (e.y1 <= top) continue;
    out.push({ top: e.y0 - top, bottom: e.y1 - top, left: e.x0 - colLeft, right: e.x1 - colLeft, full: e.full });
  }
  return out;
}

export function bandsKey(b: Band[]): string {
  return b.map((x) => `${x.top.toFixed(1)},${x.bottom.toFixed(1)},${x.left.toFixed(1)},${x.right.toFixed(1)},${x.full ? 1 : 0}`).join(';');
}

/** Narrowest room shown beside a float before the line moves below it, px. */
const MIN_ROOM = 36;

/**
 * Text area [left, right] of a line occupying [y, y + h) beside the bands, and how far it must move down to find
 * room (0 when it fits where it is).
 */
export function lineRoom(bands: Band[], y: number, h: number, left: number, right: number): { left: number; right: number; down: number } {
  let down = 0;
  for (let guard = 0; guard < 16; guard++) {
    let l = left;
    let r = right;
    let blockedTo = -1;
    for (const b of bands) {
      if (b.bottom <= y + down || b.top >= y + down + h) continue;
      if (b.full || (b.left <= l + 0.5 && b.right >= r - 0.5)) {
        blockedTo = Math.max(blockedTo, b.bottom);
        continue;
      }
      // Text goes on the wider side of the float.
      if (b.left - l >= r - b.right) r = Math.min(r, b.left);
      else l = Math.max(l, b.right);
    }
    if (blockedTo < 0 && r - l >= MIN_ROOM) return { left: l, right: r, down };
    // No room here: move below the lowest band that blocks this line.
    let next = blockedTo;
    if (next < 0) for (const b of bands) if (b.bottom > y + down && b.top < y + down + h) next = Math.max(next, b.bottom);
    if (next <= y + down) return { left: l, right: r, down };
    down = next - y;
  }
  return { left, right, down };
}
