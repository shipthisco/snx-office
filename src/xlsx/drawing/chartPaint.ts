/**
 * Read-only chart rendering on a canvas: column/bar (clustered, stacked, 100%), line, area, scatter, pie and
 * doughnut, with title, legend, value axis ticks and gridlines. Data comes from live cell values (the
 * series references), falling back to the values cached in the chart part.
 */
import { FormulaError } from '../../formula/types';
import { parseRange, type Workbook } from '../model';
import type { ChartModel, DataRef } from './reader';

export type Point = string | number | null;
const MAX_POINTS = 4000;

/** Values of a chart data reference: live cells when the reference resolves, else the cached values. */
export function resolveRef(wb: Workbook, ref: DataRef): Point[] {
  if (!ref.ref) return ref.cache;
  const text = ref.ref.replace(/^\(|\)$/g, '');
  const bang = text.lastIndexOf('!');
  if (bang < 0 || text.includes(',')) return ref.cache;
  const sheetName = text.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
  const range = parseRange(text.slice(bang + 1).replace(/\$/g, ''));
  const sheet = wb.getSheet(sheetName);
  if (!range || !sheet) return ref.cache;
  const out: Point[] = [];
  const byRow = range.r2 - range.r1 >= range.c2 - range.c1;
  const len = byRow ? range.r2 - range.r1 + 1 : range.c2 - range.c1 + 1;
  for (let i = 0; i < Math.min(len, MAX_POINTS); i++) {
    const v = byRow ? sheet.getValue(range.r1 + i, range.c1) : sheet.getValue(range.r1, range.c1 + i);
    out.push(v instanceof FormulaError ? null : typeof v === 'boolean' ? Number(v) : v);
  }
  return out;
}

export interface ChartData {
  title: string | null;
  cats: string[];
  series: { name: string; values: (number | null)[]; xs: (number | null)[]; color: string }[];
}

export function chartData(wb: Workbook, m: ChartModel, palette: string[]): ChartData {
  const series: ChartData['series'] = [];
  let cats: string[] = [];
  let k = 0;
  for (const g of m.groups) {
    for (const s of g.series) {
      const vals = resolveRef(wb, s.val).map((v) => (typeof v === 'number' ? v : typeof v === 'string' && v.trim() !== '' && Number.isFinite(Number(v)) ? Number(v) : null));
      const catRaw = resolveRef(wb, s.cat);
      if (!cats.length && catRaw.length) cats = catRaw.map((c) => (c === null ? '' : String(c)));
      const nm = resolveRef(wb, s.name);
      series.push({
        name: nm.length ? String(nm[0] ?? '') : `Series${k + 1}`,
        values: vals,
        xs: catRaw.map((c) => (typeof c === 'number' ? c : null)),
        color: s.color ? '#' + s.color : palette[k % palette.length]!,
      });
      k++;
    }
  }
  if (!cats.length) cats = (series[0]?.values ?? []).map((_, i) => String(i + 1));
  const title = m.title === '\u0000' ? (series[0]?.name ?? null) : m.title;
  return { title, cats, series };
}

function niceStep(span: number, target: number): number {
  const raw = span / Math.max(1, target);
  const p = Math.pow(10, Math.floor(Math.log10(raw || 1)));
  const f = raw / p;
  return (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * p;
}

function fmtNum(v: number): string {
  const a = Math.abs(v);
  if (a >= 1e9) return (v / 1e9).toFixed(a % 1e9 ? 1 : 0) + 'B';
  if (a >= 1e6) return (v / 1e6).toFixed(a % 1e6 ? 1 : 0) + 'M';
  if (a >= 1e4) return (v / 1e3).toFixed(a % 1e3 ? 1 : 0) + 'K';
  return String(Math.round(v * 1000) / 1000);
}

/** Draw the chart into a context already scaled to CSS px; (w, h) in CSS px. */
export function paintChart(ctx: CanvasRenderingContext2D, m: ChartModel, d: ChartData, w: number, h: number): void {
  const font = (px: number, bold = false): string => `${bold ? '600 ' : ''}${px}px Calibri, Carlito, Arial, sans-serif`;
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, w, h);
  ctx.strokeStyle = '#d9d9d9';
  ctx.lineWidth = 1;
  ctx.strokeRect(0.5, 0.5, w - 1, h - 1);
  let top = 8;
  if (d.title) {
    ctx.font = font(14, true);
    ctx.fillStyle = '#404040';
    ctx.textAlign = 'center';
    ctx.textBaseline = 'top';
    ctx.fillText(d.title, w / 2, 8, w - 16);
    top = 30;
  }
  const g = m.groups[0];
  if (!g || !d.series.length) return;
  const pie = g.type === 'pie' || g.type === 'doughnut';
  // Legend entries: categories for pies, series otherwise.
  const entries = pie ? d.cats.map((c, i) => ({ label: c, color: pieColor(i) })) : d.series.map((s) => ({ label: s.name, color: s.color }));
  let right = w - 8;
  let bottom = h - 8;
  if (m.legend && entries.length) {
    ctx.font = font(11);
    if (m.legend === 'b' || m.legend === 't') {
      bottom -= 18;
      let x = 8;
      const y = m.legend === 't' ? top : h - 18;
      if (m.legend === 't') top += 18;
      for (const e of entries.slice(0, 30)) {
        ctx.fillStyle = e.color;
        ctx.fillRect(x, y + 3, 8, 8);
        ctx.fillStyle = '#595959';
        ctx.textAlign = 'left';
        ctx.textBaseline = 'top';
        ctx.fillText(e.label, x + 11, y + 1);
        x += 20 + ctx.measureText(e.label).width;
        if (x > w - 40) break;
      }
    } else {
      const lw = Math.min(w * 0.35, 12 + Math.max(...entries.map((e) => ctx.measureText(e.label).width)) + 8);
      right -= lw;
      let y = Math.max(top, (h - entries.length * 16) / 2);
      for (const e of entries.slice(0, Math.floor((h - top) / 16))) {
        ctx.fillStyle = e.color;
        ctx.fillRect(right + 8, y + 3, 8, 8);
        ctx.fillStyle = '#595959';
        ctx.textAlign = 'left';
        ctx.textBaseline = 'top';
        ctx.fillText(e.label, right + 20, y + 1, lw - 16);
        y += 16;
      }
    }
  }
  if (pie) return paintPie(ctx, g.type === 'doughnut', d, 8, top, right - 8, bottom - top);
  paintAxes(ctx, m, d, 8, top, right, bottom, font);
}

const PIE = ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47', '#264478', '#9E480E', '#636363', '#997300'];
function pieColor(i: number): string {
  return PIE[i % PIE.length]!;
}

function paintPie(ctx: CanvasRenderingContext2D, doughnut: boolean, d: ChartData, x: number, y: number, w: number, h: number): void {
  const vals = d.series[0]!.values.map((v) => (v && v > 0 ? v : 0));
  const total = vals.reduce((a, b) => a + b, 0);
  if (total <= 0) return;
  const r = Math.max(4, Math.min(w, h) / 2 - 4);
  const cx = x + w / 2;
  const cy = y + h / 2;
  let a = -Math.PI / 2;
  vals.forEach((v, i) => {
    const da = (v / total) * Math.PI * 2;
    ctx.fillStyle = pieColor(i);
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, r, a, a + da);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = '#ffffff';
    ctx.lineWidth = 1;
    ctx.stroke();
    a += da;
  });
  if (doughnut) {
    ctx.fillStyle = '#ffffff';
    ctx.beginPath();
    ctx.arc(cx, cy, r * 0.5, 0, Math.PI * 2);
    ctx.fill();
  }
}

function paintAxes(
  ctx: CanvasRenderingContext2D, m: ChartModel, d: ChartData, left: number, top: number, right: number, bottom: number,
  font: (px: number, bold?: boolean) => string
): void {
  const g = m.groups[0]!;
  const stacked = g.grouping === 'stacked' || g.grouping === 'percentStacked';
  const percent = g.grouping === 'percentStacked';
  const n = Math.max(d.cats.length, ...d.series.map((s) => s.values.length));
  if (!n) return;
  const scatter = g.type === 'scatter';
  // Value range.
  let lo = 0;
  let hi = 0;
  if (percent) hi = 1;
  else if (stacked) {
    for (let i = 0; i < n; i++) {
      let pos = 0;
      let neg = 0;
      for (const s of d.series) {
        const v = s.values[i] ?? 0;
        if (v >= 0) pos += v;
        else neg += v;
      }
      hi = Math.max(hi, pos);
      lo = Math.min(lo, neg);
    }
  } else {
    for (const s of d.series) for (const v of s.values) if (v !== null) {
      hi = Math.max(hi, v);
      lo = Math.min(lo, v);
    }
  }
  if (hi === lo) hi = lo + 1;
  const step = niceStep(hi - lo, 5);
  lo = Math.floor(lo / step) * step;
  hi = Math.ceil(hi / step) * step;
  const horizontal = g.type === 'bar' && g.dir === 'bar';
  ctx.font = font(10);
  const labelW = Math.max(ctx.measureText(fmtNum(hi)).width, ctx.measureText(fmtNum(lo)).width) + 6;
  const catLabelW = horizontal ? Math.min((right - left) * 0.3, Math.max(...d.cats.map((c) => ctx.measureText(c).width)) + 6) : 0;
  const px = left + (horizontal ? catLabelW : labelW);
  const py = top + 4;
  const pw = Math.max(10, right - px - 4);
  const ph = Math.max(10, bottom - py - 16);
  const valToPos = (v: number): number => (horizontal ? px + ((v - lo) / (hi - lo)) * pw : py + ph - ((v - lo) / (hi - lo)) * ph);
  // Gridlines + value labels.
  ctx.textBaseline = 'middle';
  for (let v = lo; v <= hi + step / 2; v += step) {
    const p = Math.round(valToPos(v)) + 0.5;
    ctx.strokeStyle = '#e5e5e5';
    ctx.beginPath();
    if (horizontal) {
      ctx.moveTo(p, py);
      ctx.lineTo(p, py + ph);
    } else {
      ctx.moveTo(px, p);
      ctx.lineTo(px + pw, p);
    }
    ctx.stroke();
    ctx.fillStyle = '#595959';
    const lab = percent ? Math.round(v * 100) + '%' : fmtNum(v);
    if (horizontal) {
      ctx.textAlign = 'center';
      ctx.fillText(lab, p, py + ph + 8);
    } else {
      ctx.textAlign = 'right';
      ctx.fillText(lab, px - 4, p);
    }
  }
  // Category labels (thinned to fit).
  const band = (horizontal ? ph : pw) / n;
  const every = Math.max(1, Math.ceil((horizontal ? 14 : 40) / band));
  ctx.fillStyle = '#595959';
  for (let i = 0; i < n; i += every) {
    const c = d.cats[i] ?? String(i + 1);
    if (horizontal) {
      ctx.textAlign = 'right';
      ctx.fillText(c, px - 4, py + band * (i + 0.5), catLabelW - 4);
    } else {
      ctx.textAlign = 'center';
      ctx.fillText(c, px + band * (i + 0.5), py + ph + 8, band * every - 2);
    }
  }
  const zero = valToPos(Math.max(lo, Math.min(hi, 0)));
  for (const grp of m.groups) {
    const series = d.series.slice(m.groups.slice(0, m.groups.indexOf(grp)).reduce((a, x) => a + x.series.length, 0)).slice(0, grp.series.length);
    if (grp.type === 'bar') {
      const k = stacked ? 1 : series.length;
      const bw = (band * 0.65) / Math.max(1, k);
      const base = new Float64Array(n);
      const baseNeg = new Float64Array(n);
      series.forEach((s, si) => {
        ctx.fillStyle = s.color;
        for (let i = 0; i < n; i++) {
          let v = s.values[i];
          if (v === null || v === undefined) continue;
          if (percent) {
            const tot = series.reduce((a, x) => a + Math.abs(x.values[i] ?? 0), 0);
            v = tot ? v / tot : 0;
          }
          const from = stacked ? (v >= 0 ? base[i]! : baseNeg[i]!) : 0;
          const to = from + v;
          if (stacked) {
            if (v >= 0) base[i] = to;
            else baseNeg[i] = to;
          }
          const off = band * i + band * 0.175 + (stacked ? 0 : si * bw);
          const a = valToPos(from === 0 && !stacked ? Math.max(lo, Math.min(hi, 0)) : from);
          const b = valToPos(to);
          if (horizontal) ctx.fillRect(Math.min(a, b), py + off, Math.abs(b - a), bw);
          else ctx.fillRect(px + off, Math.min(a, b), bw, Math.abs(b - a));
        }
      });
    } else {
      for (const s of series) {
        ctx.strokeStyle = s.color;
        ctx.fillStyle = s.color;
        ctx.lineWidth = 2;
        ctx.beginPath();
        let started = false;
        const xsOk = scatter && s.xs.some((x) => x !== null);
        let xlo = Infinity;
        let xhi = -Infinity;
        if (xsOk) for (const x of s.xs) if (x !== null) { xlo = Math.min(xlo, x); xhi = Math.max(xhi, x); }
        const pts: [number, number][] = [];
        for (let i = 0; i < n; i++) {
          const v = s.values[i];
          if (v === null || v === undefined) {
            started = false;
            continue;
          }
          const x = xsOk && s.xs[i] !== null ? px + ((s.xs[i]! - xlo) / (xhi - xlo || 1)) * pw : px + band * (i + 0.5);
          const y = valToPos(v);
          pts.push([x, y]);
          if (!started) ctx.moveTo(x, y);
          else ctx.lineTo(x, y);
          started = true;
        }
        if (grp.type === 'area' && pts.length) {
          ctx.lineTo(pts[pts.length - 1]![0], zero);
          ctx.lineTo(pts[0]![0], zero);
          ctx.closePath();
          ctx.globalAlpha = 0.6;
          ctx.fill();
          ctx.globalAlpha = 1;
        } else if (!scatter || grp.series.length) ctx.stroke();
        if (scatter) for (const [x, y] of pts) ctx.fillRect(x - 2.5, y - 2.5, 5, 5);
      }
    }
  }
  // Axis line at zero.
  ctx.strokeStyle = '#bfbfbf';
  ctx.beginPath();
  if (horizontal) {
    ctx.moveTo(Math.round(zero) + 0.5, py);
    ctx.lineTo(Math.round(zero) + 0.5, py + ph);
  } else {
    ctx.moveTo(px, Math.round(zero) + 0.5);
    ctx.lineTo(px + pw, Math.round(zero) + 0.5);
  }
  ctx.stroke();
}
