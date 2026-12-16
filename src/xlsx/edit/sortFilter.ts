/**
 * Sorting and AutoFilter. Pure helpers (comparison in Excel's order, header detection, current
 * region, filter predicates, filterColumn XML) plus the undoable operations built on Ops.region().
 */
import { FormulaError, type Scalar } from '../../formula/types';
import { MAX_ROW, formatRange, parseRange, translateFormula, type Range, type Sheet } from '../model';
import { formatCell } from '../view/cellCache';
import { axisExtra, type EditContext, type Extra, type Ops } from './ops';
import { snapshot } from './snapshot';

// ----- comparison ----------------------------------------------------------------------------

function rank(v: Scalar): number {
  if (typeof v === 'number') return 0;
  if (typeof v === 'string') return v === '' ? 4 : 1;
  if (typeof v === 'boolean') return 2;
  if (v instanceof FormulaError) return 3;
  return 4;
}

const collator = typeof Intl !== 'undefined' ? new Intl.Collator('en', { sensitivity: 'base', numeric: false }) : null;

/** Excel sort order: numbers < text < booleans < errors; blanks last in both directions (handled by caller). */
export function compareValues(a: Scalar, b: Scalar): number {
  const ra = rank(a);
  const rb = rank(b);
  if (ra !== rb) return ra - rb;
  if (ra === 0) return (a as number) - (b as number);
  if (ra === 1) return collator ? collator.compare(a as string, b as string) : (a as string).toLowerCase().localeCompare((b as string).toLowerCase());
  if (ra === 2) return Number(a) - Number(b);
  return 0;
}

export interface SortKey {
  /** Absolute column index. */
  col: number;
  asc: boolean;
}

/**
 * Stable permutation of row indices 0..n-1 sorting `cols[k][i]` (one array per key). Each key
 * column is first turned into integer ranks (sorting only its distinct values, with the collator),
 * so the main sort compares plain numbers: ~10x faster than collating on every comparison.
 */
export function sortPermutation(cols: Scalar[][], asc: boolean[]): number[] {
  const n = cols[0]?.length ?? 0;
  const ranks = cols.map((col, k) => rankColumn(col, asc[k] ?? true));
  const idx = new Uint32Array(n);
  for (let i = 0; i < n; i++) idx[i] = i;
  idx.sort((x, y) => {
    for (let k = 0; k < ranks.length; k++) {
      const d = ranks[k]![x]! - ranks[k]![y]!;
      if (d !== 0) return d;
    }
    return x - y;
  });
  return Array.from(idx);
}

/** Dense ranks in sort order (descending already applied); blanks rank last either way. */
function rankColumn(col: Scalar[], asc: boolean): Int32Array {
  const n = col.length;
  const out = new Int32Array(n);
  const nums: number[] = [];
  const others = new Map<Scalar, number>();
  for (let i = 0; i < n; i++) {
    const v = col[i]!;
    if (typeof v === 'number') nums.push(v);
    else if (v !== null && v !== '' && !others.has(v)) others.set(v, 0);
  }
  // Numbers come before every other type: rank them by value, then the rest by compareValues.
  const numSorted = Float64Array.from(nums).sort();
  const numRank = new Map<number, number>();
  let rnk = 0;
  for (let i = 0; i < numSorted.length; i++) if (i === 0 || numSorted[i] !== numSorted[i - 1]) numRank.set(numSorted[i]!, rnk++);
  const rest = [...others.keys()].sort(compareValues);
  for (let i = 0; i < rest.length; i++) {
    if (i > 0 && compareValues(rest[i - 1]!, rest[i]!) === 0) others.set(rest[i]!, rnk - 1);
    else others.set(rest[i]!, rnk++);
  }
  for (let i = 0; i < n; i++) {
    const v = col[i]!;
    const r = v === null || v === '' ? null : typeof v === 'number' ? numRank.get(v)! : others.get(v)!;
    out[i] = r === null ? rnk : asc ? r : -r;
  }
  return out;
}

/** Excel's guess whether the first row of a range is a header. */
export function detectHeader(sheet: Sheet, r: Range): boolean {
  if (r.r2 <= r.r1) return false;
  let anyText = false;
  let differs = false;
  for (let c = r.c1; c <= r.c2; c++) {
    const v = sheet.getValue(r.r1, c);
    if (v === null) continue;
    if (typeof v !== 'string') return false;
    anyText = true;
    const below = sheet.getValue(r.r1 + 1, c);
    if (below !== null && typeof below !== 'string') differs = true;
    const f1 = sheet.ctx.styles.resolve(sheet.getStyle(r.r1, c)).font;
    const f2 = sheet.ctx.styles.resolve(sheet.getStyle(r.r1 + 1, c)).font;
    if (!!f1.b !== !!f2.b) differs = true;
  }
  return anyText && differs;
}

/** The contiguous block of non-empty cells around (row, col) — Excel's "current region". */
export function currentRegion(sheet: Sheet, row: number, col: number): Range {
  const has = (r: number, c: number): boolean => r >= 0 && c >= 0 && sheet.cells.type(r, c) > 1;
  const out: Range = { r1: row, c1: col, r2: row, c2: col };
  const rowHas = (r: number): boolean => {
    for (let c = Math.max(0, out.c1 - 1); c <= out.c2 + 1; c++) if (has(r, c)) return true;
    return false;
  };
  const colHas = (c: number): boolean => {
    for (let r = Math.max(0, out.r1 - 1); r <= Math.min(MAX_ROW, out.r2 + 1); r++) if (has(r, c)) return true;
    return false;
  };
  for (let changed = true; changed; ) {
    changed = false;
    while (out.r2 < sheet.cells.maxRow && rowHas(out.r2 + 1)) {
      out.r2++;
      changed = true;
    }
    while (out.r1 > 0 && rowHas(out.r1 - 1)) {
      out.r1--;
      changed = true;
    }
    while (out.c2 < sheet.cells.maxCol && colHas(out.c2 + 1)) {
      out.c2++;
      changed = true;
    }
    while (out.c1 > 0 && colHas(out.c1 - 1)) {
      out.c1--;
      changed = true;
    }
  }
  return out;
}

// ----- filter model --------------------------------------------------------------------------

export type CondOp = 'eq' | 'ne' | 'gt' | 'ge' | 'lt' | 'le' | 'begins' | 'ends' | 'contains' | 'notContains';

export interface Condition {
  op: CondOp;
  val: string;
}

export interface ColumnFilter {
  /** Allowed display texts ('' = blanks). */
  values?: Set<string>;
  conds?: Condition[];
  /** true = all conditions must hold, false = any. */
  and?: boolean;
}

export interface FilterState {
  range: Range;
  cols: Map<number, ColumnFilter>;
}

const states = new WeakMap<Sheet, FilterState>();

/** Current filter of a sheet (rebuilt from the file's autoFilter on first use). */
export function filterState(sheet: Sheet): FilterState | null {
  const af = sheet.autoFilter;
  if (!af) {
    states.delete(sheet);
    return null;
  }
  let st = states.get(sheet);
  const range = parseRange(af.ref);
  if (!range) return null;
  if (!st || formatRange(st.range) !== formatRange(range)) {
    st = { range, cols: parseFilterXml(af.inner, range.c1) };
    states.set(sheet, st);
  }
  return st;
}

function cloneState(s: FilterState | null): FilterState | null {
  if (!s) return null;
  const cols = new Map<number, ColumnFilter>();
  for (const [k, v] of s.cols) cols.set(k, { values: v.values ? new Set(v.values) : undefined, conds: v.conds?.map((c) => ({ ...c })), and: v.and });
  return { range: { ...s.range }, cols };
}

function num(s: string): number | null {
  const t = s.trim();
  if (t === '') return null;
  const n = Number(t.replace(/,/g, ''));
  return Number.isFinite(n) ? n : null;
}

export function testCondition(c: Condition, text: string, value: Scalar): boolean {
  const t = text.toLowerCase();
  const v = c.val.toLowerCase();
  const nv = num(c.val);
  const nx = typeof value === 'number' ? value : num(text);
  const cmp = (): number => (nv !== null && nx !== null ? nx - nv : t.localeCompare(v));
  switch (c.op) {
    case 'eq': return nv !== null && nx !== null ? nx === nv : t === v;
    case 'ne': return nv !== null && nx !== null ? nx !== nv : t !== v;
    case 'gt': return text !== '' && cmp() > 0;
    case 'ge': return text !== '' && cmp() >= 0;
    case 'lt': return text !== '' && cmp() < 0;
    case 'le': return text !== '' && cmp() <= 0;
    case 'begins': return t.startsWith(v);
    case 'ends': return t.endsWith(v);
    case 'contains': return t.includes(v);
    case 'notContains': return !t.includes(v);
  }
}

export function passes(f: ColumnFilter, text: string, value: Scalar): boolean {
  if (f.values && !f.values.has(text)) return false;
  if (f.conds && f.conds.length) {
    const res = f.conds.map((c) => testCondition(c, text, value));
    return f.and === false ? res.some(Boolean) : res.every(Boolean);
  }
  return true;
}

const OP_XML: Record<CondOp, string> = { eq: 'equal', ne: 'notEqual', gt: 'greaterThan', ge: 'greaterThanOrEqual', lt: 'lessThan', le: 'lessThanOrEqual', begins: 'equal', ends: 'equal', contains: 'equal', notContains: 'notEqual' };

function xmlEsc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** filterColumn elements for the autoFilter (round-trips to Excel). */
export function filterXml(st: FilterState): string {
  let out = '';
  for (const [col, f] of [...st.cols].sort((a, b) => a[0] - b[0])) {
    const id = col - st.range.c1;
    if (f.values) {
      const blank = f.values.has('');
      const vals = [...f.values].filter((v) => v !== '').map((v) => `<filter val="${xmlEsc(v)}"/>`).join('');
      out += `<filterColumn colId="${id}"><filters${blank ? ' blank="1"' : ''}>${vals}</filters></filterColumn>`;
    } else if (f.conds?.length) {
      const items = f.conds.map((c) => {
        const val = c.op === 'begins' ? c.val + '*' : c.op === 'ends' ? '*' + c.val : c.op === 'contains' || c.op === 'notContains' ? `*${c.val}*` : c.val;
        return `<customFilter${c.op === 'eq' ? '' : ` operator="${OP_XML[c.op]}"`} val="${xmlEsc(val)}"/>`;
      }).join('');
      out += `<filterColumn colId="${id}"><customFilters${f.and !== false && f.conds.length > 1 ? ' and="1"' : ''}>${items}</customFilters></filterColumn>`;
    }
  }
  return out;
}

function unesc(s: string): string {
  return s.replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
}

/** Read value lists / custom filters from the file's autoFilter inner XML. */
export function parseFilterXml(inner: string, c1: number): Map<number, ColumnFilter> {
  const out = new Map<number, ColumnFilter>();
  const re = /<filterColumn\b[^>]*colId="(\d+)"[^>]*>([\s\S]*?)<\/filterColumn>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(inner))) {
    const col = c1 + +m[1]!;
    const body = m[2]!;
    if (/<filters\b/.test(body)) {
      const values = new Set<string>();
      if (/<filters\b[^>]*blank="(1|true)"/.test(body)) values.add('');
      for (const v of body.matchAll(/<filter\b[^>]*val="([^"]*)"/g)) values.add(unesc(v[1]!));
      out.set(col, { values });
    } else if (/<customFilters\b/.test(body)) {
      const and = /<customFilters\b[^>]*and="(1|true)"/.test(body);
      const conds: Condition[] = [];
      for (const v of body.matchAll(/<customFilter\b([^>]*)\/?>/g)) {
        const op = /operator="(\w+)"/.exec(v[1]!)?.[1] ?? 'equal';
        let val = unesc(/val="([^"]*)"/.exec(v[1]!)?.[1] ?? '');
        let cop: CondOp = (Object.keys(OP_XML) as CondOp[]).find((k) => OP_XML[k] === op && !['begins', 'ends', 'contains', 'notContains'].includes(k)) ?? 'eq';
        if (val.startsWith('*') && val.endsWith('*') && val.length > 1) {
          cop = op === 'notEqual' ? 'notContains' : 'contains';
          val = val.slice(1, -1);
        } else if (val.endsWith('*')) {
          cop = 'begins';
          val = val.slice(0, -1);
        } else if (val.startsWith('*')) {
          cop = 'ends';
          val = val.slice(1);
        }
        conds.push({ op: cop, val });
      }
      out.set(col, { conds, and });
    }
  }
  return out;
}

/** Distinct display texts of a column of the filter range (data rows), with the value used for ordering. */
export function distinctValues(sheet: Sheet, col: number, r1: number, r2: number, date1904: boolean): { text: string; value: Scalar; count: number }[] {
  const map = new Map<string, { text: string; value: Scalar; count: number }>();
  let blanks = 0;
  for (let r = r1; r <= r2; r++) {
    if (sheet.cells.type(r, col) <= 1) {
      blanks++;
      continue;
    }
    const text = formatCell(sheet, r, col, date1904).text;
    const e = map.get(text);
    if (e) e.count++;
    else map.set(text, { text, value: sheet.getValue(r, col), count: 1 });
  }
  const list = [...map.values()].sort((a, b) => compareValues(a.value, b.value));
  if (blanks) list.push({ text: '', value: null, count: blanks });
  return list;
}

// ----- operations ----------------------------------------------------------------------------

export class SortFilterOps {
  constructor(private ctx: EditContext, private ops: Ops) {}

  /** Sort rows of `range` by keys; the header row (when present) stays on top. */
  sort(range: Range, keys: SortKey[], header: boolean): boolean {
    const sheet = this.ctx.view.sheet;
    if (sheet.merges.intersecting(range).length) {
      this.ctx.message('To sort, all merged cells in the range must be the same size. Unmerge them first.');
      return false;
    }
    const data: Range = { ...range, r1: range.r1 + (header ? 1 : 0) };
    if (data.r2 <= data.r1) return false;
    return this.ops.region(sheet, [data], { label: 'Sort' }, () => {
      const n = data.r2 - data.r1 + 1;
      const cols = keys.map((k) => {
        const arr: Scalar[] = new Array(n).fill(null);
        sheet.cells.forEachInColumn(k.col, data.r1, data.r2, (r) => (arr[r - data.r1] = sheet.getValue(r, k.col)));
        return arr;
      });
      const perm = sortPermutation(cols, keys.map((k) => k.asc));
      // perm[newIndex] = oldIndex; move cells accordingly.
      const dest = new Int32Array(n);
      perm.forEach((oldI, newI) => (dest[oldI] = newI));
      const snap = snapshot(sheet, data);
      const store = sheet.cells;
      for (let k = 0; k < snap.rows.length; k++) store.clear(snap.rows[k]!, snap.cols[k]!);
      for (let k = 0; k < snap.rows.length; k++) {
        const oldR = snap.rows[k]!;
        const r = data.r1 + dest[oldR - data.r1]!;
        const c = snap.cols[k]!;
        const s = snap.styles[k]!;
        if (s) store.setStyle(r, c, s);
        const f = snap.formulas[k];
        if (f) {
          const text = 'follower' in f ? f.text : f.text;
          sheet.setFormula(r, c, translateFormula(text, r - oldR, 0), null);
        }
        if (snap.types[k]! > 0) store.setValue(r, c, snap.types[k]!, snap.pays[k]!);
      }
    });
  }

  /** Turn the AutoFilter on (for `range`) or off. */
  toggleFilter(range: Range | null): boolean {
    const sheet = this.ctx.view.sheet;
    const cur = filterState(sheet);
    const rows = cur ? cur.range : range;
    if (!rows) return false;
    const extras = this.extras(sheet, rows);
    return this.ops.region(sheet, [], { label: 'Filter', values: false, layout: true, extra: extras }, () => {
      if (cur) {
        // Show every row the filter hid.
        this.applyRows(sheet, cur, new Map());
        sheet.autoFilter = null;
        states.delete(sheet);
      } else {
        sheet.autoFilter = { ref: formatRange(range!), inner: '' };
        states.set(sheet, { range: { ...range! }, cols: new Map() });
      }
    });
  }

  /** Set (or with null clear) the filter of one column and re-filter the rows. */
  setColumnFilter(col: number, f: ColumnFilter | null): boolean {
    const sheet = this.ctx.view.sheet;
    const st = filterState(sheet);
    if (!st) return false;
    return this.ops.region(sheet, [], { label: 'Filter', values: false, layout: true, extra: this.extras(sheet, st.range) }, () => {
      const next = new Map(st.cols);
      if (f) next.set(col, f);
      else next.delete(col);
      this.applyRows(sheet, st, next);
      st.cols = next;
      sheet.autoFilter = { ref: formatRange(st.range), inner: filterXml(st) };
    });
  }

  /** Re-apply the current filter (after data changed). */
  reapply(): boolean {
    const sheet = this.ctx.view.sheet;
    const st = filterState(sheet);
    if (!st || !st.cols.size) return false;
    return this.setColumnFilter([...st.cols.keys()][0]!, st.cols.get([...st.cols.keys()][0]!)!);
  }

  private extras(sheet: Sheet, range: Range): Extra[] {
    return [
      axisExtra(sheet.rows, range.r1, range.r2),
      {
        save: () => ({ af: sheet.autoFilter ? { ...sheet.autoFilter } : null, st: cloneState(states.get(sheet) ?? null) }),
        load: (s) => {
          const v = s as { af: Sheet['autoFilter']; st: FilterState | null };
          sheet.autoFilter = v.af ? { ...v.af } : null;
          if (v.st) states.set(sheet, cloneState(v.st)!);
          else states.delete(sheet);
        },
      },
    ];
  }

  /** Hide rows failing `cols`, show rows that pass (rows hidden for other reasons stay hidden unless they pass). */
  private applyRows(sheet: Sheet, st: FilterState, cols: Map<number, ColumnFilter>): void {
    const date1904 = this.ctx.wb.date1904;
    const { r1, r2 } = st.range;
    const filters = [...cols];
    for (let r = r1 + 1; r <= Math.min(r2, MAX_ROW); r++) {
      let ok = true;
      for (const [c, f] of filters) {
        const has = sheet.cells.type(r, c) > 1;
        const text = has ? formatCell(sheet, r, c, date1904).text : '';
        if (!passes(f, text, has ? sheet.getValue(r, c) : null)) {
          ok = false;
          break;
        }
      }
      const hidden = !!sheet.rows.get(r)?.hidden;
      if (ok === hidden) sheet.rows.set(r, { hidden: ok ? undefined : true });
    }
  }
}
