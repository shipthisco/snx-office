/**
 * Appearance stream content (PDF operators) for our annotations, in page user space so the form
 * XObject's /BBox equals the annotation /Rect and its /Matrix is the identity. Pure string building;
 * text is passed in already encoded by the caller (font encoding is pdf-lib's job).
 */
import { arrowSize, hexToRgb, wrapText, type Annot, type Rect } from '../annots/model';

const n = (v: number) => {
  const r = Math.round(v * 1000) / 1000;
  return Object.is(r, -0) ? '0' : String(r);
};
export const rgb = (hex: string) => hexToRgb(hex).map(n).join(' ');

export interface TextEncoder {
  /** Hex string operand for Tj, e.g. "<48656C6C6F>". */
  encode(text: string): string;
  width(text: string, size: number): number;
}

export function rectPath(r: Rect): string {
  return `${n(r[0])} ${n(r[1])} ${n(r[2] - r[0])} ${n(r[3] - r[1])} re`;
}

/** Ellipse inscribed in r, as 4 Bézier curves. */
export function ellipsePath(r: Rect): string {
  const k = 0.5523;
  const cx = (r[0] + r[2]) / 2;
  const cy = (r[1] + r[3]) / 2;
  const rx = (r[2] - r[0]) / 2;
  const ry = (r[3] - r[1]) / 2;
  const ox = rx * k;
  const oy = ry * k;
  return [
    `${n(cx + rx)} ${n(cy)} m`,
    `${n(cx + rx)} ${n(cy + oy)} ${n(cx + ox)} ${n(cy + ry)} ${n(cx)} ${n(cy + ry)} c`,
    `${n(cx - ox)} ${n(cy + ry)} ${n(cx - rx)} ${n(cy + oy)} ${n(cx - rx)} ${n(cy)} c`,
    `${n(cx - rx)} ${n(cy - oy)} ${n(cx - ox)} ${n(cy - ry)} ${n(cx)} ${n(cy - ry)} c`,
    `${n(cx + ox)} ${n(cy - ry)} ${n(cx + rx)} ${n(cy - oy)} ${n(cx + rx)} ${n(cy)} c`,
  ].join('\n');
}

export function polyline(pts: readonly number[]): string {
  if (pts.length < 2) return '';
  let s = `${n(pts[0])} ${n(pts[1])} m`;
  if (pts.length === 2) s += `\n${n(pts[0] + 0.01)} ${n(pts[1])} l`;
  for (let i = 2; i + 1 < pts.length; i += 2) s += `\n${n(pts[i])} ${n(pts[i + 1])} l`;
  return s;
}

export function arrowHeadPts(x1: number, y1: number, x2: number, y2: number, width: number): number[] {
  const len = arrowSize(width);
  const ang = Math.atan2(y2 - y1, x2 - x1);
  const a1 = ang + Math.PI - Math.PI / 7;
  const a2 = ang + Math.PI + Math.PI / 7;
  return [x2 + len * Math.cos(a1), y2 + len * Math.sin(a1), x2, y2, x2 + len * Math.cos(a2), y2 + len * Math.sin(a2)];
}

/** Content of the normal appearance. `gs` = name of an ExtGState for opacity/blend, if any. */
export function appearanceContent(a: Annot, fonts: { regular: TextEncoder; bold: TextEncoder }, gs: string | null): string {
  const out: string[] = [];
  if (gs) out.push(`/${gs} gs`);
  const col = rgb(a.color);
  switch (a.kind) {
    case 'highlight':
      out.push(`${col} rg`);
      for (const q of a.quads ?? []) out.push(rectPath(q), 'f');
      break;
    case 'underline':
    case 'strikeout':
      out.push(`${col} RG`);
      for (const q of a.quads ?? []) {
        const h = q[3] - q[1];
        const y = a.kind === 'underline' ? q[1] + h * 0.08 : q[1] + h * 0.45;
        out.push(`${n(Math.max(0.8, h * 0.07))} w`, `${n(q[0])} ${n(y)} m ${n(q[2])} ${n(y)} l S`);
      }
      break;
    case 'ink':
      out.push(`${col} RG`, `${n(a.width)} w 1 J 1 j`);
      for (const p of a.paths ?? []) out.push(polyline(p), 'S');
      break;
    case 'rect':
    case 'ellipse': {
      const i = a.width / 2;
      const r: Rect = [a.rect[0] + i, a.rect[1] + i, a.rect[2] - i, a.rect[3] - i];
      out.push(`${col} RG`, `${n(a.width)} w`);
      if (a.fill) out.push(`${rgb(a.fill)} rg`);
      out.push(a.kind === 'rect' ? rectPath(r) : ellipsePath(r), a.fill ? 'B' : 'S');
      break;
    }
    case 'line':
    case 'arrow': {
      const [x1, y1, x2, y2] = a.line ?? [a.rect[0], a.rect[1], a.rect[2], a.rect[3]];
      out.push(`${col} RG`, `${n(a.width)} w 1 J 1 j`, `${n(x1)} ${n(y1)} m ${n(x2)} ${n(y2)} l S`);
      if (a.kind === 'arrow') out.push(polyline(arrowHeadPts(x1, y1, x2, y2, a.width)), 'S');
      break;
    }
    case 'freetext': {
      const size = a.fontSize ?? 12;
      const pad = 2;
      const r = a.rect;
      const lines = wrapText(a.contents, r[2] - r[0] - pad * 2, (s) => fonts.regular.width(s, size));
      out.push(`${rectPath(r)} W n`, 'BT', `/Helv ${n(size)} Tf`, `${col} rg`, `${n(size * 1.2)} TL`);
      out.push(`${n(r[0] + pad)} ${n(r[3] - pad - size * 0.9)} Td`);
      lines.forEach((ln, i) => out.push((i ? 'T* ' : '') + `${fonts.regular.encode(ln)} Tj`));
      out.push('ET');
      break;
    }
    case 'note': {
      const r = a.rect;
      const w = r[2] - r[0];
      const k = w / 20;
      const X = (x: number) => n(r[0] + x * k);
      const Y = (y: number) => n(r[3] - y * k);
      out.push(`${col} rg 0.27 0.27 0.27 RG ${n(k)} w 1 j`);
      out.push(`${X(2)} ${Y(2)} m ${X(18)} ${Y(2)} l ${X(18)} ${Y(14)} l ${X(8)} ${Y(14)} l ${X(4)} ${Y(18)} l ${X(4)} ${Y(14)} l ${X(2)} ${Y(14)} l h B`);
      out.push(`${X(5)} ${Y(6)} m ${X(15)} ${Y(6)} l ${X(5)} ${Y(10)} m ${X(13)} ${Y(10)} l S`);
      break;
    }
    case 'stamp': {
      const r = a.rect;
      const w = a.width || 2;
      const label = a.label ?? '';
      const W = r[2] - r[0];
      const H = r[3] - r[1];
      const size = Math.max(4, Math.min(H * 0.6, (W * 0.82) / Math.max(1, label.length * 0.72)));
      const tw = fonts.bold.width(label, size);
      out.push(`${col} RG ${col} rg ${n(w)} w`);
      out.push(roundRect([r[0] + w / 2, r[1] + w / 2, r[2] - w / 2, r[3] - w / 2], Math.min(4, H / 4)), 'S');
      out.push('BT', `/HelvB ${n(size)} Tf`, `${n(r[0] + (W - tw) / 2)} ${n(r[1] + H / 2 - size * 0.35)} Td`, `${fonts.bold.encode(label)} Tj`, 'ET');
      break;
    }
  }
  return out.join('\n');
}

export function roundRect(r: Rect, rad: number): string {
  const [l, b, rr, t] = r;
  const k = rad * 0.4477;
  return [
    `${n(l + rad)} ${n(b)} m`,
    `${n(rr - rad)} ${n(b)} l`,
    `${n(rr - k)} ${n(b)} ${n(rr)} ${n(b + k)} ${n(rr)} ${n(b + rad)} c`,
    `${n(rr)} ${n(t - rad)} l`,
    `${n(rr)} ${n(t - k)} ${n(rr - k)} ${n(t)} ${n(rr - rad)} ${n(t)} c`,
    `${n(l + rad)} ${n(t)} l`,
    `${n(l + k)} ${n(t)} ${n(l)} ${n(t - k)} ${n(l)} ${n(t - rad)} c`,
    `${n(l)} ${n(b + rad)} l`,
    `${n(l)} ${n(b + k)} ${n(l + k)} ${n(b)} ${n(l + rad)} ${n(b)} c`,
    'h',
  ].join('\n');
}

/** PDF annotation /Subtype for our kinds. */
export const SUBTYPE: Record<Annot['kind'], string> = {
  highlight: 'Highlight',
  underline: 'Underline',
  strikeout: 'StrikeOut',
  ink: 'Ink',
  freetext: 'FreeText',
  note: 'Text',
  rect: 'Square',
  ellipse: 'Circle',
  line: 'Line',
  arrow: 'Line',
  stamp: 'Stamp',
};

/** QuadPoints in the order Acrobat writes them: top-left, top-right, bottom-left, bottom-right. */
export function quadPoints(quads: readonly Rect[]): number[] {
  const out: number[] = [];
  for (const q of quads) out.push(q[0], q[3], q[2], q[3], q[0], q[1], q[2], q[1]);
  return out;
}

export const STAMP_NAME: Record<string, string> = { APPROVED: 'Approved', REJECTED: 'NotApproved', DRAFT: 'Draft' };
