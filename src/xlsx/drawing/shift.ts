/**
 * Keep pictures and charts attached to their cells across row/column insert and delete.
 *
 * Drawing parts are carried in the package (and saved from it), so the anchors are rewritten in the part
 * text itself: <xdr:from>/<xdr:to> row or col indexes of the shifted sheet's drawings move like cells do
 * (an anchor inside deleted rows/cols collapses to the deletion point). Chart series references
 * (<c:f>Sheet!$B$2:$B$9</c:f>) to the shifted sheet are rewritten like formulas, in every chart of the
 * workbook. Returns the previous part texts for undo; bumps drawingEpoch so the overlay re-reads.
 */
import type { OpcPackage } from '../../core/zip';
import { relsPathFor, resolveTarget } from '../../core/zip';
import { shiftFormula } from '../../formula/rewrite';
import type { Sheet, Workbook } from '../model';
import { readRels } from '../io/sheetParts';

let epoch = 0;

/** Changes whenever drawing parts were rewritten (overlays compare it to know when to re-read). */
export function drawingEpoch(): number {
  return epoch;
}

/** Part path -> previous text. */
export type DrawingBackup = Map<string, string>;

function shiftPoint(i: number, at: number, count: number): { i: number; clamp: boolean } {
  if (i < at) return { i, clamp: false };
  if (count > 0) return { i: i + count, clamp: false };
  const end = at - count; // first index after the deleted block
  if (i >= end) return { i: i + count, clamp: false };
  return { i: at, clamp: true };
}

/** Rewrite the anchors of one drawing part; null when nothing changed. */
export function shiftAnchorsXml(xml: string, axis: 'row' | 'col', at: number, count: number): string | null {
  let changed = false;
  const tag = axis === 'row' ? 'row' : 'col';
  const out = xml.replace(/<((?:[\w.-]+:)?)(from|to)>([\s\S]*?)<\/\1\2>/g, (whole, pre: string, which: string, body: string) => {
    let clamp = false;
    let next = body.replace(new RegExp(`<((?:[\\w.-]+:)?)${tag}>(\\d+)</\\1${tag}>`), (m, p: string, v: string) => {
      const r = shiftPoint(Number(v), at, count);
      clamp = r.clamp;
      return r.i === Number(v) ? m : `<${p}${tag}>${r.i}</${p}${tag}>`;
    });
    if (clamp) {
      // the anchor cell was deleted: the object starts/ends at the deletion edge
      const off = `${tag}Off`;
      next = next.replace(new RegExp(`<((?:[\\w.-]+:)?)${off}>-?\\d+</\\1${off}>`), (_m, p: string) => `<${p}${off}>0</${p}${off}>`);
    }
    if (next === body) return whole;
    changed = true;
    return `<${pre}${which}>${next}</${pre}${which}>`;
  });
  return changed ? out : null;
}

/** Rewrite chart series references to `sheetName`; null when nothing changed. */
export function shiftChartXml(xml: string, sheetName: string, axis: 'row' | 'col', at: number, count: number): string | null {
  let changed = false;
  const out = xml.replace(/<((?:[\w.-]+:)?)f>([^<]*)<\/\1f>/g, (whole, p: string, f: string) => {
    const text = unescapeXml(f);
    // chart refs are always sheet-qualified; '' as the formula sheet keeps unqualified ones untouched
    const next = shiftFormula(text, '', sheetName, axis, at, count);
    if (next === text) return whole;
    changed = true;
    return `<${p}f>${escapeXml(next)}</${p}f>`;
  });
  return changed ? out : null;
}

function unescapeXml(s: string): string {
  return s.replace(/&(lt|gt|quot|apos|amp);/g, (_m, e: string) => ({ lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' })[e] ?? '');
}

function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function chartPaths(pkg: OpcPackage, drawingPath: string): string[] {
  const rels = readRels(pkg.text(relsPathFor(drawingPath)));
  return rels.filter((r) => !r.external && /\/chart[^/]*$/.test(r.type)).map((r) => resolveTarget(drawingPath, r.target));
}

/** Shift the drawings of `sheet` and every chart reference to it. Returns the previous texts (empty: none). */
export function shiftDrawings(wb: Workbook, sheet: Sheet, axis: 'row' | 'col', at: number, count: number): DrawingBackup {
  const backup: DrawingBackup = new Map();
  const pkg = wb.pkg;
  if (!pkg || count === 0) return backup;
  const put = (path: string, next: string | null, prev: string): void => {
    if (next === null) return;
    if (!backup.has(path)) backup.set(path, prev);
    pkg.setText(path, next);
  };
  for (const d of sheet.drawings) {
    const xml = pkg.text(d.path);
    if (xml) put(d.path, shiftAnchorsXml(xml, axis, at, count), xml);
  }
  const seen = new Set<string>();
  for (const s of wb.sheets)
    for (const d of s.drawings)
      for (const c of chartPaths(pkg, d.path)) {
        if (seen.has(c)) continue;
        seen.add(c);
        const xml = pkg.text(c);
        if (xml) put(c, shiftChartXml(xml, sheet.name, axis, at, count), xml);
      }
  if (backup.size) epoch++;
  return backup;
}

/** Undo of shiftDrawings. */
export function restoreDrawings(wb: Workbook, backup: DrawingBackup): void {
  const pkg = wb.pkg;
  if (!pkg || !backup.size) return;
  for (const [path, text] of backup) pkg.setText(path, text);
  epoch++;
}
