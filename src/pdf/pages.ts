/**
 * Page list model (pure). The viewer shows an ordered list of entries; each entry points at a page
 * of a source document (0 = the opened file, >0 = a merged file or a generated blank page) plus a
 * user rotation. Page operations only rewrite this list — the source bytes stay untouched until save.
 * Entry keys are stable across reorders, so annotations, thumbnails and caches follow their page.
 */

export interface PageEntry {
  /** Stable identity of this page in the session. */
  key: number;
  /** Source document id: 0 = original file; others are merged files or blank-page sources. */
  src: number;
  /** 0-based page index inside the source document. */
  index: number;
  /** Extra clockwise rotation chosen by the user (0/90/180/270), saved as /Rotate. */
  rotate: number;
  /** Set for inserted blank pages (size in PDF points). */
  blank?: { w: number; h: number };
}

let nextKey = 1_000_000;
export function newKey(): number {
  return nextKey++;
}

export function initialPages(count: number, src = 0): PageEntry[] {
  const out: PageEntry[] = new Array(count);
  for (let i = 0; i < count; i++) out[i] = { key: i, src, index: i, rotate: 0 };
  return out;
}

const norm = (r: number) => (((Math.round(r / 90) * 90) % 360) + 360) % 360;

export function rotatePages(list: readonly PageEntry[], which: readonly number[], delta: number): PageEntry[] {
  const set = new Set(which);
  return list.map((e, i) => (set.has(i) ? { ...e, rotate: norm(e.rotate + delta) } : e));
}

export function deletePages(list: readonly PageEntry[], which: readonly number[]): PageEntry[] {
  const set = new Set(which);
  return list.filter((_, i) => !set.has(i));
}

/** Move the pages at `which` (any order) so they sit, in their original relative order, before index `to` of the old list. */
export function movePages(list: readonly PageEntry[], which: readonly number[], to: number): PageEntry[] {
  const set = new Set(which);
  const moving = list.filter((_, i) => set.has(i));
  const before = list.slice(0, to).filter((_, i) => !set.has(i));
  const after = list.slice(to).filter((_, i) => !set.has(i + to));
  return [...before, ...moving, ...after];
}

export function insertPages(list: readonly PageEntry[], at: number, pages: readonly PageEntry[]): PageEntry[] {
  const i = Math.max(0, Math.min(list.length, at));
  return [...list.slice(0, i), ...pages, ...list.slice(i)];
}

/** True when the list is the untouched original document (save can skip page work). */
export function isIdentity(list: readonly PageEntry[], originalCount: number): boolean {
  if (list.length !== originalCount) return false;
  for (let i = 0; i < list.length; i++) {
    const e = list[i];
    if (e.src !== 0 || e.index !== i || e.rotate !== 0) return false;
  }
  return true;
}

/** For every new position, the position the same key had in `prev` (-1 if new). */
export function remapIndices(prev: readonly PageEntry[], next: readonly PageEntry[]): number[] {
  const pos = new Map<number, number>();
  prev.forEach((e, i) => pos.set(e.key, i));
  return next.map((e) => pos.get(e.key) ?? -1);
}

/** A minimal valid one-page PDF of the given size (points), used as the source of inserted blank pages. */
export function blankPdf(w: number, h: number): Uint8Array {
  const objs = ['<< /Type /Catalog /Pages 2 0 R >>', '<< /Type /Pages /Kids [3 0 R] /Count 1 >>', `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${w} ${h}] /Resources << >> >>`];
  let out = '%PDF-1.4\n';
  const offsets: number[] = [];
  objs.forEach((o, i) => {
    offsets.push(out.length);
    out += `${i + 1} 0 obj\n${o}\nendobj\n`;
  });
  const xref = out.length;
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (const off of offsets) out += String(off).padStart(10, '0') + ' 00000 n \n';
  out += `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return new TextEncoder().encode(out);
}
