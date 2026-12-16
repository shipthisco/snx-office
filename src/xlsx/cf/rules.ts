/**
 * Conditional formatting evaluation for one sheet, built for painting speed:
 *  - Only cells the grid actually paints are evaluated (the painter asks per visible cell), and results are
 *    memoised per cell until the next data change, so scrolling re-uses them.
 *  - Range-wide statistics (min/max for colour scales and data bars, top-N thresholds, averages, duplicate
 *    counts) are computed once per rule per data version, lazily, by a sparse scan of the rule's ranges.
 *  - Constant operands ("100", "\"Paid\"") are parsed once; formula operands are translated relative to the
 *    rule's anchor cell and evaluated through a graph-less formula engine (no dependency graph needed).
 * Supported: cellIs, expression, colorScale (2/3 stops), dataBar, iconSet, top10, aboveAverage,
 * duplicateValues / uniqueValues, containsText / notContainsText / beginsWith / endsWith, containsBlanks /
 * notContainsBlanks, containsErrors / notContainsErrors, timePeriod.
 */
import { FormulaError } from '../../formula/types';
import { compareScalars } from '../../formula/values';
import { translateFormulaBy } from '../../formula/rewrite';
import { jsDateToSerial } from '../../formula/dates';
import type { CellDecoration } from '../view/paint';
import { stripFuturePrefixes, type CfRule, type CfValueObject, type Color, type ConditionalFormat, type Dxf, type Range, type Scalar, type Sheet, type StyleSheet } from '../model';

/** Evaluates a formula (no '=') as if it were in (row, col) of `sheet`. */
export type CfEvaluator = (formula: string, sheet: string, row: number, col: number) => Scalar;

interface Stats {
  nums: Float64Array;
  sorted: boolean;
  min: number;
  max: number;
  mean: number;
  std: number;
  counts: Map<string | number, number> | null;
}

interface RuleEntry {
  rule: CfRule;
  ranges: Range[];
  /** Top-left of the first range: relative references in the rule formulas are relative to it. */
  anchorRow: number;
  anchorCol: number;
  dxf: CellDecoration | null;
  /** Pre-parsed constant operands (undefined = must evaluate). */
  consts: (Scalar | undefined)[];
  stats: Stats | null;
}

const MAX_CACHE = 50_000;

export class CfFormatter {
  private entries: RuleEntry[] = [];
  private cache = new Map<number, CellDecoration | null>();
  private seenVersion = -1;
  private builtFrom: ConditionalFormat[] | null = null;
  private today = 0;

  constructor(private sheet: Sheet, private styles: StyleSheet, private evaluate: CfEvaluator) {}

  /** True when the sheet has any rule (the painter can skip decoration otherwise). */
  get active(): boolean {
    this.sync();
    return this.entries.length > 0;
  }

  /** Data changed (formula results, edits): drop memoised results and statistics. */
  invalidate(): void {
    this.cache.clear();
    for (const e of this.entries) e.stats = null;
  }

  /** The painter's hook: the extra look of (row, col), or null. */
  readonly decorate = (row: number, col: number): CellDecoration | null => {
    this.sync();
    const key = row * 16384 + col;
    const hit = this.cache.get(key);
    if (hit !== undefined) return hit;
    const d = this.compute(row, col);
    if (this.cache.size >= MAX_CACHE) this.cache.clear();
    this.cache.set(key, d);
    return d;
  };

  private sync(): void {
    const s = this.sheet;
    if (this.builtFrom !== s.conditionalFormats) this.build();
    if (s.version !== this.seenVersion) {
      this.seenVersion = s.version;
      this.invalidate();
    }
  }

  private build(): void {
    const list = this.sheet.conditionalFormats;
    this.builtFrom = list;
    this.cache.clear();
    const out: RuleEntry[] = [];
    for (const cf of list) {
      const first = cf.ranges[0];
      if (!first) continue;
      for (const rule of cf.rules) {
        out.push({
          rule,
          ranges: cf.ranges,
          anchorRow: first.r1,
          anchorCol: first.c1,
          dxf: rule.dxfId !== undefined ? dxfDecoration(this.styles, this.styles.dxfs.items[rule.dxfId]) : null,
          consts: rule.formulas.map(constOf),
          stats: null,
        });
      }
    }
    out.sort((a, b) => a.rule.priority - b.rule.priority);
    this.entries = out;
  }

  private compute(row: number, col: number): CellDecoration | null {
    let out: CellDecoration | null = null;
    let v: Scalar | undefined;
    this.today = 0;
    for (const e of this.entries) {
      if (!inRanges(e.ranges, row, col)) continue;
      if (v === undefined) v = this.sheet.getValue(row, col);
      const r = e.rule;
      let applied: CellDecoration | null = null;
      switch (r.type) {
        case 'colorScale': {
          const fill = this.colorScale(e, v);
          if (fill) applied = { fill };
          break;
        }
        case 'dataBar': {
          const bar = this.dataBar(e, v);
          if (bar) applied = bar;
          break;
        }
        case 'iconSet': {
          const icon = this.iconSet(e, v);
          if (icon) applied = icon;
          break;
        }
        default:
          if (this.matches(e, v, row, col)) applied = e.dxf ?? {};
      }
      if (!applied) continue;
      // Earlier (higher-priority) rules win per property.
      out = merge(applied, out);
      if (r.stopIfTrue) break;
    }
    return out;
  }

  // ----- boolean rules ---------------------------------------------------------------------------

  private operand(e: RuleEntry, i: number, row: number, col: number): Scalar {
    const c = e.consts[i];
    if (c !== undefined) return c;
    const f = e.rule.formulas[i];
    if (f === undefined) return null;
    const text = translateFormulaBy(stripFuturePrefixes(f), row - e.anchorRow, col - e.anchorCol);
    return this.evaluate(text, this.sheet.name, row, col);
  }

  private matches(e: RuleEntry, v: Scalar, row: number, col: number): boolean {
    const r = e.rule;
    switch (r.type) {
      case 'cellIs': {
        if (v === null && r.operator !== 'equal' && r.operator !== 'notEqual') v = 0;
        const a = this.operand(e, 0, row, col);
        const cmp = (x: Scalar, y: Scalar): number | null => {
          const c = compareScalars(x, y);
          return c instanceof FormulaError ? null : c;
        };
        const c1 = cmp(v, a);
        if (c1 === null) return false;
        switch (r.operator) {
          case 'equal': return c1 === 0;
          case 'notEqual': return c1 !== 0;
          case 'greaterThan': return c1 > 0;
          case 'lessThan': return c1 < 0;
          case 'greaterThanOrEqual': return c1 >= 0;
          case 'lessThanOrEqual': return c1 <= 0;
          case 'between':
          case 'notBetween': {
            const c2 = cmp(v, this.operand(e, 1, row, col));
            if (c2 === null) return false;
            const lo = cmp(a, this.operand(e, 1, row, col)) ?? 0;
            // Excel accepts the bounds in either order.
            const inside = lo <= 0 ? c1 >= 0 && c2 <= 0 : c1 <= 0 && c2 >= 0;
            return r.operator === 'between' ? inside : !inside;
          }
          default: return false;
        }
      }
      case 'expression':
        return truthy(this.operand(e, 0, row, col));
      case 'containsText':
      case 'notContainsText':
      case 'beginsWith':
      case 'endsWith': {
        if (r.text === undefined) return r.formulas.length ? truthy(this.operand(e, 0, row, col)) : false;
        if (v instanceof FormulaError) return false;
        const t = v === null ? '' : String(v).toLowerCase();
        const q = r.text.toLowerCase();
        if (r.type === 'containsText') return t.includes(q);
        if (r.type === 'notContainsText') return !t.includes(q);
        return r.type === 'beginsWith' ? t.startsWith(q) : t.endsWith(q);
      }
      case 'containsBlanks':
        return v === null || (typeof v === 'string' && v.trim() === '');
      case 'notContainsBlanks':
        return !(v === null || (typeof v === 'string' && v.trim() === ''));
      case 'containsErrors':
        return v instanceof FormulaError;
      case 'notContainsErrors':
        return !(v instanceof FormulaError);
      case 'top10': {
        if (typeof v !== 'number') return false;
        const s = this.stats(e);
        if (!s.nums.length) return false;
        sortStats(s);
        const n = s.nums.length;
        let k = r.rank ?? 10;
        if (r.percent) k = Math.max(1, Math.floor((n * k) / 100));
        k = Math.max(1, Math.min(n, k));
        return r.bottom ? v <= s.nums[k - 1]! : v >= s.nums[n - k]!;
      }
      case 'aboveAverage': {
        if (typeof v !== 'number') return false;
        const s = this.stats(e);
        if (!s.nums.length) return false;
        const above = r.aboveAverage !== false;
        const off = (r.stdDev ?? 0) * s.std;
        if (above) return r.equalAverage ? v >= s.mean + off : v > s.mean + off;
        return r.equalAverage ? v <= s.mean - off : v < s.mean - off;
      }
      case 'duplicateValues':
      case 'uniqueValues': {
        const k = valueKey(v);
        if (k === null) return false;
        const n = this.counts(e).get(k) ?? 0;
        return r.type === 'duplicateValues' ? n > 1 : n === 1;
      }
      case 'timePeriod':
        return typeof v === 'number' && inPeriod(Math.floor(v), r.timePeriod ?? '', this.todaySerial());
      default:
        return false;
    }
  }

  private todaySerial(): number {
    if (!this.today) this.today = Math.floor(jsDateToSerial(new Date()));
    return this.today;
  }

  // ----- statistics --------------------------------------------------------------------------------

  private stats(e: RuleEntry): Stats {
    if (e.stats) return e.stats;
    const list: number[] = [];
    let sum = 0;
    for (const rg of e.ranges) {
      this.sheet.cells.forEachInRange(rg.r1, rg.c1, rg.r2, rg.c2, (_r, _c, b, i) => {
        const x = this.sheet.valueAt(b, i);
        if (typeof x === 'number') {
          list.push(x);
          sum += x;
        }
      });
    }
    const nums = Float64Array.from(list);
    let min = Infinity;
    let max = -Infinity;
    for (let i = 0; i < nums.length; i++) {
      const x = nums[i]!;
      if (x < min) min = x;
      if (x > max) max = x;
    }
    const mean = nums.length ? sum / nums.length : 0;
    let sq = 0;
    for (let i = 0; i < nums.length; i++) sq += (nums[i]! - mean) ** 2;
    e.stats = { nums, sorted: false, min, max, mean, std: nums.length ? Math.sqrt(sq / nums.length) : 0, counts: null };
    return e.stats;
  }

  private counts(e: RuleEntry): Map<string | number, number> {
    const s = this.stats(e);
    if (s.counts) return s.counts;
    const m = new Map<string | number, number>();
    for (const rg of e.ranges) {
      this.sheet.cells.forEachInRange(rg.r1, rg.c1, rg.r2, rg.c2, (_r, _c, b, i) => {
        const k = valueKey(this.sheet.valueAt(b, i));
        if (k !== null) m.set(k, (m.get(k) ?? 0) + 1);
      });
    }
    s.counts = m;
    return m;
  }

  /** Threshold value of a cfvo for the rule's data. */
  private threshold(e: RuleEntry, vo: CfValueObject | undefined, fallback: 'min' | 'max'): number | null {
    const s = this.stats(e);
    if (!s.nums.length) return null;
    const type = vo?.type ?? fallback;
    const val = vo?.val !== undefined ? Number(vo.val) : NaN;
    switch (type) {
      case 'min':
      case 'autoMin':
        return s.min;
      case 'max':
      case 'autoMax':
        return s.max;
      case 'num':
        if (Number.isFinite(val)) return val;
        return this.formulaNumber(e, vo?.val);
      case 'percent': {
        const p = Number.isFinite(val) ? val : (this.formulaNumber(e, vo?.val) ?? 0);
        return s.min + ((s.max - s.min) * p) / 100;
      }
      case 'percentile': {
        const p = Number.isFinite(val) ? val : (this.formulaNumber(e, vo?.val) ?? 50);
        sortStats(s);
        return percentile(s.nums, p / 100);
      }
      case 'formula':
        return this.formulaNumber(e, vo?.val);
      default:
        return fallback === 'min' ? s.min : s.max;
    }
  }

  private formulaNumber(e: RuleEntry, f: string | undefined): number | null {
    if (f === undefined) return null;
    const c = constOf(f);
    const v = c !== undefined ? c : this.evaluate(stripFuturePrefixes(f), this.sheet.name, e.anchorRow, e.anchorCol);
    return typeof v === 'number' ? v : null;
  }

  // ----- visual rules ------------------------------------------------------------------------------

  private colorScale(e: RuleEntry, v: Scalar): string | null {
    const cs = e.rule.colorScale;
    if (!cs || typeof v !== 'number' || cs.colors.length < 2) return null;
    const n = Math.min(cs.cfvo.length, cs.colors.length);
    const stops: number[] = [];
    for (let i = 0; i < n; i++) {
      const t = this.threshold(e, cs.cfvo[i], i === 0 ? 'min' : 'max');
      if (t === null) return null;
      stops.push(t);
    }
    const colors = cs.colors.slice(0, n).map((c) => rgbOf(this.styles, c));
    if (v <= stops[0]!) return hex(colors[0]!);
    if (v >= stops[n - 1]!) return hex(colors[n - 1]!);
    for (let i = 0; i < n - 1; i++) {
      const a = stops[i]!;
      const b = stops[i + 1]!;
      if (v >= a && v <= b) return hex(mix(colors[i]!, colors[i + 1]!, b === a ? 0 : (v - a) / (b - a)));
    }
    return null;
  }

  private dataBar(e: RuleEntry, v: Scalar): CellDecoration | null {
    const db = e.rule.dataBar;
    if (!db || typeof v !== 'number') return null;
    const lo = this.threshold(e, db.cfvo[0], 'min');
    const hi = this.threshold(e, db.cfvo[1], 'max');
    if (lo === null || hi === null) return null;
    const color = hex(rgbOf(this.styles, db.color ?? { rgb: 'FF638EC6' }));
    let frac: number;
    if (lo < 0 && hi > 0) {
      // Negative values grow left from an axis placed at zero.
      const axis = -lo / (hi - lo);
      const len = v >= 0 ? (v / hi) * (1 - axis) : (v / -lo) * axis;
      return { bar: { start: axis, len: Math.max(-axis, Math.min(1 - axis, len)), color, negColor: '#FF0000' }, hideText: db.showValue === false };
    }
    frac = hi === lo ? 1 : (v - lo) / (hi - lo);
    frac = 0.1 + 0.8 * Math.max(0, Math.min(1, frac));
    return { bar: { start: 0, len: frac, color }, hideText: db.showValue === false };
  }

  private iconSet(e: RuleEntry, v: Scalar): CellDecoration | null {
    const is = e.rule.iconSet;
    if (!is || typeof v !== 'number') return null;
    const name = is.iconSet ?? '3TrafficLights1';
    const n = Math.max(3, Math.min(5, parseInt(name, 10) || 3));
    let idx = 0;
    for (let i = 1; i < Math.min(n, is.cfvo.length); i++) {
      const t = this.threshold(e, is.cfvo[i], 'min');
      if (t !== null && v >= t) idx = i;
    }
    if (is.reverse) idx = n - 1 - idx;
    return { icon: { set: name, index: idx, count: n }, hideText: is.showValue === false };
  }
}

// ----- helpers -------------------------------------------------------------------------------------

/** Lower-priority look `low` under the already accumulated `high` (high wins per property). */
function merge(low: CellDecoration, high: CellDecoration | null): CellDecoration {
  return high ? Object.assign({}, low, high) : Object.assign({}, low);
}

function inRanges(ranges: Range[], row: number, col: number): boolean {
  for (const r of ranges) if (row >= r.r1 && row <= r.r2 && col >= r.c1 && col <= r.c2) return true;
  return false;
}

/** A constant operand ("10", "-2.5", "\"text\"", TRUE), or undefined when it needs evaluation. */
export function constOf(f: string): Scalar | undefined {
  const t = f.trim();
  if (/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(t)) return Number(t);
  if (/^"([^"]|"")*"$/.test(t)) return t.slice(1, -1).replace(/""/g, '"');
  if (/^true$/i.test(t)) return true;
  if (/^false$/i.test(t)) return false;
  return undefined;
}

function truthy(v: Scalar): boolean {
  if (typeof v === 'number') return v !== 0;
  if (typeof v === 'boolean') return v;
  return false;
}

function valueKey(v: Scalar): string | number | null {
  if (v === null || v instanceof FormulaError) return null;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? 'b1' : 'b0';
  return v === '' ? null : 's' + v.toLowerCase();
}

function sortStats(s: Stats): void {
  if (!s.sorted) {
    s.nums.sort();
    s.sorted = true;
  }
}

/** PERCENTILE.INC over sorted numbers. */
function percentile(sorted: Float64Array, p: number): number {
  const n = sorted.length;
  if (n === 1) return sorted[0]!;
  const h = (n - 1) * Math.max(0, Math.min(1, p));
  const lo = Math.floor(h);
  const hi = Math.min(n - 1, lo + 1);
  return sorted[lo]! + (h - lo) * (sorted[hi]! - sorted[lo]!);
}

function inPeriod(d: number, period: string, today: number): boolean {
  const dow = (s: number): number => (s + 6) % 7; // 0 = Sunday for 1900 serials
  const weekStart = today - dow(today);
  const ym = (s: number): number => {
    const dt = new Date(Date.UTC(1899, 11, 30) + s * 86400000);
    return dt.getUTCFullYear() * 12 + dt.getUTCMonth();
  };
  switch (period) {
    case 'today': return d === today;
    case 'yesterday': return d === today - 1;
    case 'tomorrow': return d === today + 1;
    case 'last7Days': return d <= today && d > today - 7;
    case 'thisWeek': return d >= weekStart && d < weekStart + 7;
    case 'lastWeek': return d >= weekStart - 7 && d < weekStart;
    case 'nextWeek': return d >= weekStart + 7 && d < weekStart + 14;
    case 'thisMonth': return ym(d) === ym(today);
    case 'lastMonth': return ym(d) === ym(today) - 1;
    case 'nextMonth': return ym(d) === ym(today) + 1;
    default: return false;
  }
}

type Rgb = [number, number, number];

function rgbOf(styles: StyleSheet, c: Color): Rgb {
  const css = styles.colors.css(c, '#000000')!;
  return [parseInt(css.slice(1, 3), 16), parseInt(css.slice(3, 5), 16), parseInt(css.slice(5, 7), 16)];
}

function mix(a: Rgb, b: Rgb, t: number): Rgb {
  return [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t, a[2] + (b[2] - a[2]) * t];
}

function hex(c: Rgb): string {
  return '#' + c.map((x) => Math.round(x).toString(16).padStart(2, '0')).join('').toUpperCase();
}

/** Painter-ready look of a differential format. */
export function dxfDecoration(styles: StyleSheet, dxf: Dxf | undefined): CellDecoration | null {
  if (!dxf) return null;
  const d: CellDecoration = {};
  const f = dxf.fill;
  if (f) {
    // In dxfs a solid fill's colour is normally bgColor (patternType omitted); honour fg when solid is explicit.
    const c = f.patternType === 'solid' ? (f.fg ?? f.bg) : (f.bg ?? f.fg);
    const css = f.patternType === 'none' ? null : styles.colors.css(c, null);
    if (css) d.fill = css;
  }
  const font = dxf.font;
  if (font) {
    const c = styles.colors.css(font.color, null);
    if (c) d.color = c;
    if (font.b !== undefined) d.bold = font.b;
    if (font.i !== undefined) d.italic = font.i;
    if (font.strike !== undefined) d.strike = font.strike;
    if (font.u !== undefined) d.underline = font.u !== 'none';
  }
  return d;
}
