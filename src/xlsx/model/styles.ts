/**
 * Workbook style table (styles.xml model). Records are immutable and append-only: existing indices
 * never change, so unedited sheet parts stay valid, and new formats are interned (deduplicated) by a
 * stable key. Records read from the file keep their raw XML so the writer re-emits them byte-for-byte.
 */
import type { Alignment, Border, Dxf, Fill, Font, Protection, ResolvedStyle, StylePatch, Xf } from './types';
import { BUILTIN_NUM_FMTS, builtinIdFor, isDateFormat } from './numFormats';
import { ColorResolver } from './colors';

/** Deterministic JSON with sorted keys and undefined/false-y defaults dropped. */
export function stableKey(v: unknown): string {
  if (v === null || typeof v !== 'object') return JSON.stringify(v ?? null);
  if (Array.isArray(v)) return '[' + v.map(stableKey).join(',') + ']';
  const o = v as Record<string, unknown>;
  const keys = Object.keys(o).filter((k) => o[k] !== undefined).sort();
  return '{' + keys.map((k) => JSON.stringify(k) + ':' + stableKey(o[k])).join(',') + '}';
}

class Pool<T> {
  items: T[] = [];
  raw: (string | undefined)[] = [];
  private keys: Map<string, number> | null = null;

  add(item: T, raw?: string): number {
    const id = this.items.length;
    this.items.push(item);
    this.raw.push(raw);
    this.keys?.set(stableKey(item), id);
    return id;
  }

  intern(item: T): { id: number; added: boolean } {
    if (!this.keys) {
      this.keys = new Map();
      for (let i = this.items.length - 1; i >= 0; i--) this.keys.set(stableKey(this.items[i]), i);
    }
    const k = stableKey(item);
    const hit = this.keys.get(k);
    if (hit !== undefined) return { id: hit, added: false };
    return { id: this.add(item), added: true };
  }
}

export class StyleSheet {
  /** Custom number formats (id >= 164, or overrides of built-ins). */
  numFmts = new Map<number, string>();
  readonly fonts = new Pool<Font>();
  readonly fills = new Pool<Fill>();
  readonly borders = new Pool<Border>();
  readonly cellXfs = new Pool<Xf>();
  readonly cellStyleXfs = new Pool<Xf>();
  readonly dxfs = new Pool<Dxf>();
  /** Unmodelled top-level sections of styles.xml by element name (cellStyles, tableStyles, colors, extLst...). */
  rawSections = new Map<string, string>();
  /** Original root start tag (keeps namespace declarations / mc:Ignorable). */
  rootTag = '';
  /** Number of custom numFmts read from the file, to know if that section changed. */
  readonly colors = new ColorResolver();
  /** True once anything was added after reading. */
  dirty = false;

  private resolved: (ResolvedStyle | undefined)[] = [];
  private dateFlags: (boolean | undefined)[] = [];
  private numFmtByCode: Map<string, number> | null = null;

  /** A workbook default style table: Calibri 11, no fill, no border, General. */
  static createDefault(): StyleSheet {
    const s = new StyleSheet();
    s.fonts.add({ name: 'Calibri', sz: 11, family: 2, scheme: 'minor', color: { theme: 1 } });
    s.fills.add({ patternType: 'none' });
    s.fills.add({ patternType: 'gray125' });
    s.borders.add({});
    s.cellStyleXfs.add({ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 });
    s.cellXfs.add({ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0 });
    s.rawSections.set('cellStyles', '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>');
    s.dirty = true;
    return s;
  }

  get xfCount(): number {
    return this.cellXfs.items.length;
  }

  numFmtCode(id: number): string {
    return this.numFmts.get(id) ?? BUILTIN_NUM_FMTS[id] ?? 'General';
  }

  /** Id for a format code: built-in id when one matches, else an existing or new custom id. */
  numFmtId(code: string): number {
    const b = builtinIdFor(code);
    if (b !== undefined && !this.numFmts.has(b)) return b;
    if (!this.numFmtByCode) {
      this.numFmtByCode = new Map();
      for (const [id, c] of this.numFmts) if (!this.numFmtByCode.has(c)) this.numFmtByCode.set(c, id);
    }
    let id = this.numFmtByCode.get(code);
    if (id === undefined) {
      id = 164;
      for (const k of this.numFmts.keys()) if (k >= id) id = k + 1;
      this.numFmts.set(id, code);
      this.numFmtByCode.set(code, id);
      this.dirty = true;
    }
    return id;
  }

  /** Default font (font 0), used to fill gaps in partial font records. */
  get defaultFont(): Font {
    return this.fonts.items[0] ?? { name: 'Calibri', sz: 11 };
  }

  /** Fully resolved style for a cellXfs index (cached). */
  resolve(xf: number): ResolvedStyle {
    let r = this.resolved[xf];
    if (r) return r;
    const x = this.cellXfs.items[xf] ?? this.cellXfs.items[0] ?? { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 };
    const base = this.defaultFont;
    const f = this.fonts.items[x.fontId] ?? base;
    const font: Font = f === base ? base : { ...f, name: f.name ?? base.name, sz: f.sz ?? base.sz };
    r = {
      xf,
      font,
      fill: this.fills.items[x.fillId] ?? {},
      border: this.borders.items[x.borderId] ?? {},
      numFmtId: x.numFmtId,
      numFmt: this.numFmtCode(x.numFmtId),
      alignment: x.alignment ?? {},
      protection: x.protection ?? {},
      quotePrefix: !!x.quotePrefix,
    };
    this.resolved[xf] = r;
    return r;
  }

  /** True when the cell format shows numbers as dates/times. */
  isDate(xf: number): boolean {
    let v = this.dateFlags[xf];
    if (v === undefined) {
      const x = this.cellXfs.items[xf];
      v = x ? isDateFormat(this.numFmtCode(x.numFmtId)) : false;
      this.dateFlags[xf] = v;
    }
    return v;
  }

  internFont(f: Font): number {
    return this.track(this.fonts.intern(clean(f)));
  }
  internFill(f: Fill): number {
    return this.track(this.fills.intern(clean(f)));
  }
  internBorder(b: Border): number {
    return this.track(this.borders.intern(clean(b)));
  }
  internXf(x: Xf): number {
    return this.track(this.cellXfs.intern(clean(x)));
  }
  addDxf(d: Dxf): number {
    return this.track(this.dxfs.intern(clean(d)));
  }

  private track(r: { id: number; added: boolean }): number {
    if (r.added) this.dirty = true;
    return r.id;
  }

  /** Derive (and intern) a cell format from `xf` with a patch applied. Returns the new xf index. */
  derive(xf: number, patch: StylePatch): number {
    const x: Xf = { ...(this.cellXfs.items[xf] ?? this.cellXfs.items[0]!) };
    const apply = { ...(x.apply ?? {}) };
    if (patch.font) {
      const cur = this.fonts.items[x.fontId] ?? this.defaultFont;
      x.fontId = this.internFont({ ...cur, ...patch.font });
      apply.font = true;
    }
    if (patch.fill !== undefined) {
      x.fillId = patch.fill === null ? 0 : this.internFill(patch.fill);
      apply.fill = true;
    }
    if (patch.border !== undefined) {
      const cur = this.borders.items[x.borderId] ?? {};
      x.borderId = patch.border === null ? 0 : this.internBorder({ ...cur, ...patch.border });
      apply.border = true;
    }
    if (patch.numFmt !== undefined) {
      x.numFmtId = this.numFmtId(patch.numFmt);
      apply.numberFormat = true;
    }
    if (patch.alignment !== undefined) {
      const a: Alignment | undefined = patch.alignment === null ? undefined : { ...(x.alignment ?? {}), ...patch.alignment };
      x.alignment = a && Object.values(a).some((v) => v !== undefined) ? a : undefined;
      apply.alignment = true;
    }
    if (patch.protection) {
      const p: Protection = { ...(x.protection ?? {}), ...patch.protection };
      x.protection = p;
      apply.protection = true;
    }
    x.apply = apply;
    return this.internXf(x);
  }
}

/** Drop undefined keys recursively so equal records produce equal keys. */
function clean<T>(v: T): T {
  if (v === null || typeof v !== 'object' || Array.isArray(v)) return v;
  const out: Record<string, unknown> = {};
  for (const [k, val] of Object.entries(v as Record<string, unknown>)) {
    if (val === undefined) continue;
    out[k] = typeof val === 'object' && val !== null && !Array.isArray(val) ? clean(val) : val;
  }
  return out as T;
}
