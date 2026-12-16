/**
 * Drawing parts (xl/drawings/drawingN.xml) -> positioned objects: pictures and charts with their anchors.
 * Charts (xl/charts/chartN.xml) -> a small chart model whose series keep their source references so the
 * view can re-read live cell values. Read-only: the parts themselves are preserved verbatim on save.
 */
import type { OpcPackage } from '../../core/zip';
import { relsPathFor, resolveTarget } from '../../core/zip';
import { at, kid, kids, parseTree, rootOf, type XEl } from '../io/xmlTree';
import { readRels } from '../io/sheetParts';

export const EMU_PER_PX = 9525;

export interface CellAnchor {
  col: number;
  /** Offset inside the column, EMU. */
  colOff: number;
  row: number;
  rowOff: number;
}

export interface Anchor {
  from?: CellAnchor;
  to?: CellAnchor;
  /** Size in EMU (oneCellAnchor / absoluteAnchor). */
  ext?: { cx: number; cy: number };
  /** Absolute position in EMU (absoluteAnchor). */
  pos?: { x: number; y: number };
}

export interface DrawingObject {
  kind: 'image' | 'chart';
  name: string;
  anchor: Anchor;
  /** Package path of the image / chart part. */
  path: string;
}

function n(el: XEl | undefined, name: string): number {
  const c = kid(el, name);
  return c ? Number(c.text) || 0 : 0;
}

function cellAnchor(el: XEl | undefined): CellAnchor | undefined {
  if (!el) return undefined;
  return { col: n(el, 'col'), colOff: n(el, 'colOff'), row: n(el, 'row'), rowOff: n(el, 'rowOff') };
}

/** Depth-first search for the first descendant with a local name. */
export function find(el: XEl | undefined, name: string): XEl | undefined {
  if (!el) return undefined;
  for (const c of el.children) {
    if (c.name === name) return c;
    const d = find(c, name);
    if (d) return d;
  }
  return undefined;
}

export function readDrawing(pkg: OpcPackage, path: string): DrawingObject[] {
  const src = pkg.text(path);
  if (!src) return [];
  const rels = readRels(pkg.text(relsPathFor(path)));
  const target = (id: string | undefined): string | null => {
    const r = id ? rels.find((x) => x.id === id) : undefined;
    return r && !r.external ? resolveTarget(path, r.target) : null;
  };
  const root = rootOf(parseTree(src));
  const out: DrawingObject[] = [];
  for (const a of root.children) {
    if (a.name !== 'twoCellAnchor' && a.name !== 'oneCellAnchor' && a.name !== 'absoluteAnchor') continue;
    const anchor: Anchor = { from: cellAnchor(kid(a, 'from')), to: cellAnchor(kid(a, 'to')) };
    const ext = kid(a, 'ext');
    if (ext) anchor.ext = { cx: Number(at(ext, 'cx')) || 0, cy: Number(at(ext, 'cy')) || 0 };
    const pos = kid(a, 'pos');
    if (pos) anchor.pos = { x: Number(at(pos, 'x')) || 0, y: Number(at(pos, 'y')) || 0 };
    const pic = kid(a, 'pic');
    const frame = kid(a, 'graphicFrame');
    if (pic) {
      const blip = find(pic, 'blip');
      const p = target(blip?.attrs['r:embed'] ?? blip?.attrs['embed']);
      if (p) out.push({ kind: 'image', name: at(find(pic, 'cNvPr'), 'name') ?? '', anchor, path: p });
    } else if (frame) {
      const chart = find(frame, 'chart');
      const p = target(chart?.attrs['r:id'] ?? chart?.attrs['id']);
      if (p) out.push({ kind: 'chart', name: at(find(frame, 'cNvPr'), 'name') ?? '', anchor, path: p });
    }
  }
  return out;
}

// ----- charts ----------------------------------------------------------------------------------------

export type ChartType = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar';

export interface DataRef {
  /** Formula text of the reference, e.g. 'Sheet1'!$B$2:$B$9. */
  ref?: string;
  /** Cached values from the file (used when the reference cannot be read). */
  cache: (string | number | null)[];
}

export interface ChartSeries {
  name: DataRef;
  cat: DataRef;
  val: DataRef;
  /** Explicit fill/line colour (hex without '#'), when the file sets one. */
  color?: string;
}

export interface ChartGroup {
  type: ChartType;
  /** Bars: 'col' (vertical) or 'bar' (horizontal). */
  dir: 'col' | 'bar';
  grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard';
  series: ChartSeries[];
}

export interface ChartModel {
  title: string | null;
  groups: ChartGroup[];
  legend: 'r' | 'l' | 't' | 'b' | null;
}

const TYPES: Record<string, ChartType> = {
  barChart: 'bar', bar3DChart: 'bar', lineChart: 'line', line3DChart: 'line', areaChart: 'area', area3DChart: 'area',
  pieChart: 'pie', pie3DChart: 'pie', ofPieChart: 'pie', doughnutChart: 'doughnut', scatterChart: 'scatter', bubbleChart: 'scatter',
  radarChart: 'radar',
};

function richText(el: XEl | undefined): string {
  if (!el) return '';
  let s = '';
  const walk = (e: XEl): void => {
    if (e.name === 't') s += e.text;
    else for (const c of e.children) walk(c);
    if (e.name === 'p' && s && !s.endsWith('\n')) s += ' ';
  };
  walk(el);
  return s.trim();
}

function dataRef(el: XEl | undefined): DataRef {
  if (!el) return { cache: [] };
  const holder = kid(el, 'numRef') ?? kid(el, 'strRef') ?? kid(el, 'multiLvlStrRef');
  const lit = kid(el, 'numLit') ?? kid(el, 'strLit');
  const cacheEl = holder ? (kid(holder, 'numCache') ?? kid(holder, 'strCache') ?? kid(holder, 'multiLvlStrCache')) : lit;
  const cache: (string | number | null)[] = [];
  if (cacheEl) {
    const count = Number(at(kid(cacheEl, 'ptCount'), 'val')) || 0;
    for (let i = 0; i < count; i++) cache.push(null);
    const isNum = cacheEl.name === 'numCache' || cacheEl.name === 'numLit';
    for (const pt of kids(cacheEl, 'pt')) {
      const idx = Number(at(pt, 'idx')) || 0;
      const v = kid(pt, 'v')?.text ?? '';
      cache[idx] = isNum ? (v === '' ? null : Number(v)) : v;
    }
  }
  const f = holder ? kid(holder, 'f')?.text : undefined;
  // A series name may be plain text (<c:v>).
  if (!holder && !lit) {
    const v = kid(el, 'v');
    if (v) cache.push(v.text);
  }
  return f ? { ref: f, cache } : { cache };
}

function seriesColor(ser: XEl): string | undefined {
  const sp = kid(ser, 'spPr');
  const solid = kid(sp, 'solidFill') ?? kid(kid(sp, 'ln'), 'solidFill');
  const rgb = kid(solid, 'srgbClr');
  return rgb ? at(rgb, 'val') : undefined;
}

export function readChart(src: string): ChartModel {
  const root = rootOf(parseTree(src));
  const chart = kid(root, 'chart');
  const titleEl = kid(chart, 'title');
  const autoDeleted = at(kid(chart, 'autoTitleDeleted'), 'val') === '1';
  const plot = kid(chart, 'plotArea');
  const groups: ChartGroup[] = [];
  for (const g of plot?.children ?? []) {
    const type = TYPES[g.name];
    if (!type) continue;
    const grouping = (at(kid(g, 'grouping'), 'val') ?? (type === 'bar' ? 'clustered' : 'standard')) as ChartGroup['grouping'];
    const series: ChartSeries[] = kids(g, 'ser').map((ser) => {
      const s: ChartSeries = {
        name: dataRef(kid(ser, 'tx')),
        cat: dataRef(kid(ser, 'cat') ?? kid(ser, 'xVal')),
        val: dataRef(kid(ser, 'val') ?? kid(ser, 'yVal')),
      };
      const c = seriesColor(ser);
      if (c) s.color = c;
      return s;
    });
    groups.push({ type, dir: at(kid(g, 'barDir'), 'val') === 'bar' ? 'bar' : 'col', grouping, series });
  }
  let title: string | null = null;
  if (titleEl) {
    title = richText(kid(kid(titleEl, 'tx'), 'rich'));
    if (!title) {
      const f = dataRef(kid(titleEl, 'tx'));
      title = f.cache.length ? String(f.cache[0] ?? '') : null;
    }
    // A title element without text means "series name" for single-series charts.
    if (!title && groups[0]?.series.length === 1) title = '\u0000';
  } else if (!autoDeleted && groups.length === 1 && groups[0]!.series.length === 1 && (groups[0]!.type === 'pie' || groups[0]!.type === 'doughnut')) {
    title = '\u0000';
  }
  const legendEl = kid(chart, 'legend');
  const legend = legendEl ? ((at(kid(legendEl, 'legendPos'), 'val') ?? 'r') as ChartModel['legend']) : null;
  return { title, groups, legend };
}
