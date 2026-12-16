/**
 * Mapping between screen (client) coordinates and PDF user space for one page, given the page
 * element's on-screen box, the page's view box and the total displayed rotation. Pure.
 */
import type { Rect } from './model';

export interface PageFrame {
  /** pdf.js page.view: [x1, y1, x2, y2] in user space. */
  view: [number, number, number, number];
  /** Total clockwise rotation on screen: /Rotate + user page rotation + view rotation. */
  rot: number;
  /** Page element client box. */
  box: { left: number; top: number; width: number; height: number };
}

/** Client point → PDF user space. */
export function clientToPdf(f: PageFrame, cx: number, cy: number): [number, number] {
  const u = f.box.width ? (cx - f.box.left) / f.box.width : 0;
  const v = f.box.height ? (cy - f.box.top) / f.box.height : 0;
  let fx: number, fy: number;
  switch (((f.rot % 360) + 360) % 360) {
    case 90:
      fx = v;
      fy = 1 - u;
      break;
    case 180:
      fx = 1 - u;
      fy = 1 - v;
      break;
    case 270:
      fx = 1 - v;
      fy = u;
      break;
    default:
      fx = u;
      fy = v;
  }
  const [x1, y1, x2, y2] = f.view;
  return [x1 + fx * (x2 - x1), y2 - fy * (y2 - y1)];
}

/** PDF user space point → client point (inverse of clientToPdf). */
export function pdfToClient(f: PageFrame, x: number, y: number): [number, number] {
  const [x1, y1, x2, y2] = f.view;
  const fx = (x - x1) / (x2 - x1 || 1);
  const fy = (y2 - y) / (y2 - y1 || 1);
  let u: number, v: number;
  switch (((f.rot % 360) + 360) % 360) {
    case 90:
      u = 1 - fy;
      v = fx;
      break;
    case 180:
      u = 1 - fx;
      v = 1 - fy;
      break;
    case 270:
      u = fy;
      v = 1 - fx;
      break;
    default:
      u = fx;
      v = fy;
  }
  return [f.box.left + u * f.box.width, f.box.top + v * f.box.height];
}

/** Client rect → axis-aligned PDF rect. */
export function clientRectToPdf(f: PageFrame, r: { left: number; top: number; right: number; bottom: number }): Rect {
  const a = clientToPdf(f, r.left, r.top);
  const b = clientToPdf(f, r.right, r.bottom);
  return [Math.min(a[0], b[0]), Math.min(a[1], b[1]), Math.max(a[0], b[0]), Math.max(a[1], b[1])];
}

/** CSS px per PDF unit on screen for this frame (for handle sizes, hit slop). */
export function pxPerUnit(f: PageFrame): number {
  const [x1, y1, x2, y2] = f.view;
  const rotated = f.rot % 180 !== 0;
  const w = rotated ? y2 - y1 : x2 - x1;
  return w ? f.box.width / w : 1;
}
