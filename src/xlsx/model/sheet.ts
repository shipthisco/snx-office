/**
 * One worksheet: packed cell store + row/col props + merges + sheet-level features. Cell values are
 * addressed by 0-based (row, col). Sheets read from a file may be parsed lazily: call ensureLoaded()
 * (Workbook.getSheet does it for you) before touching cells.
 */
import { FormulaError, type FormulaErrorCode } from '../../formula/types';
import type {
  AutoFilter, Cell, CellType, ColProps, Comment, ConditionalFormat, DataValidation, DrawingRef, Hyperlink,
  Range, RichRun, RowProps, Scalar, SheetState, SheetView, Color,
} from './types';
import { CellStore, T_BLANK, T_BOOL, T_EMPTY, T_ERR, T_NUM, T_STR, type Block } from './cellStore';
import { AxisProps } from './axis';
import { MergeIndex } from './merges';
import { translateFormula } from './refs';
import type { StringTable } from './strings';
import type { StyleSheet } from './styles';

export const ERROR_CODES: readonly FormulaErrorCode[] = [
  '#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#CIRC!',
];
const ERROR_OBJECTS = ERROR_CODES.map((c) => new FormulaError(c));
const ERROR_INDEX = new Map<string, number>(ERROR_CODES.map((c, i) => [c, i]));

export function errorIndex(code: string): number {
  return ERROR_INDEX.get(code) ?? ERROR_INDEX.get('#VALUE!')!;
}
export function errorObject(index: number): FormulaError {
  return ERROR_OBJECTS[index] ?? ERROR_OBJECTS[2]!;
}

/** Formula stored on a cell. Shared-formula followers do not have one; they point to a SharedGroup. */
export interface FormulaRec {
  text: string;
  kind?: 'array' | 'dataTable';
  /** Array / dataTable range as written in the file. */
  ref?: string;
  /** Extra <f> attributes (dataTable dt2D/dtr/r1/r2, aca, ca...) kept for round-trip. */
  attrs?: Record<string, string>;
  /** Set on the master cell of a shared group. */
  group?: number;
}

/** A shared formula (one formula filled over a range). Followers compute their text on demand. */
export interface SharedGroup {
  row: number;
  col: number;
  text: string;
  ref: Range;
}

/** Things a sheet needs from its workbook. */
export interface SheetContext {
  strings: StringTable;
  styles: StyleSheet;
}

/** An original top-level worksheet element kept verbatim (pageSetup, tableParts, extLst...). */
export interface RawElement {
  name: string;
  xml: string;
}

export class Sheet {
  name: string;
  state: SheetState = 'visible';
  tabColor?: Color;
  /** sheetId attribute in workbook.xml (stable, independent of order). */
  sheetId = 0;
  /** Chartsheets / dialogsheets are kept verbatim; only worksheets have cells. */
  kind: 'worksheet' | 'chartsheet' | 'dialogsheet' | 'macrosheet' = 'worksheet';

  readonly cells = new CellStore();
  readonly rows = new AxisProps<RowProps>();
  readonly cols = new AxisProps<ColProps>();
  readonly merges = new MergeIndex();
  /** Default row height in points / default column width in characters. */
  defaultRowHeight = 15;
  defaultColWidth = 8.43;
  /** Extra sheetFormatPr attributes for round-trip. */
  formatPrAttrs: Record<string, string> = {};
  view: SheetView = { frozenRows: 0, frozenCols: 0, showGridLines: true, zoom: 100, extraAttrs: {} };

  formulas: (FormulaRec | undefined)[] = [];
  sharedGroups: SharedGroup[] = [];
  /** Rare per-cell attributes (cm, vm, ph) keyed by row * 16384 + col. */
  cellAttrs = new Map<number, string>();

  autoFilter: AutoFilter | null = null;
  conditionalFormats: ConditionalFormat[] = [];
  dataValidations: DataValidation[] = [];
  /** Attributes of <dataValidations> (disablePrompts...). */
  dataValidationsAttrs: Record<string, string> = {};
  hyperlinks: Hyperlink[] = [];
  comments: Comment[] = [];
  /** Comments were edited: the writer regenerates the comments part and its VML note shapes. */
  commentsEdited = false;
  drawings: DrawingRef[] = [];

  /** Original top-level elements we do not model, in file order. */
  raw: RawElement[] = [];
  /** Original root start tag (namespaces, mc:Ignorable). */
  rootTag = '';
  /** Package path of this sheet part (e.g. xl/worksheets/sheet1.xml) and its rel id in workbook.xml. */
  partPath = '';
  rId = '';

  /** Set by any mutation; clean sheets read from a file are written back verbatim. */
  dirty = false;
  /** Incremented by every mutation (cheap change detection for views). */
  version = 0;

  private loader: (() => void) | null = null;

  constructor(name: string, readonly ctx: SheetContext) {
    this.name = name;
  }

  // ----- lazy loading ------------------------------------------------------------------------

  /** Install a parser that fills this sheet on first access. */
  setLoader(fn: () => void): void {
    this.loader = fn;
  }
  get loaded(): boolean {
    return this.loader === null;
  }
  ensureLoaded(): this {
    const l = this.loader;
    if (l) {
      this.loader = null;
      l();
    }
    return this;
  }

  touch(): void {
    this.dirty = true;
    this.version++;
  }

  // ----- reading -----------------------------------------------------------------------------

  /** Cell value (computed value for formula cells). Blank = null. */
  getValue(r: number, c: number): Scalar {
    const s = this.cells;
    const t = s.type(r, c);
    if (t <= T_BLANK) return null;
    return this.decode(t, s.payload(r, c));
  }

  /** Decode a stored (type, payload) pair. */
  decode(t: number, n: number): Scalar {
    switch (t) {
      case T_NUM: return n;
      case T_STR: return this.ctx.strings.get(n);
      case T_BOOL: return n !== 0;
      case T_ERR: return errorObject(n);
      default: return null;
    }
  }

  /** Value at a block slot (for fast iteration via cells.forEachInColumn). */
  valueAt(b: Block, i: number): Scalar {
    return this.decode(b.t[i]!, b.n[i]!);
  }

  getType(r: number, c: number): CellType | null {
    switch (this.cells.type(r, c)) {
      case T_EMPTY: return null;
      case T_NUM: return 'n';
      case T_STR: return 's';
      case T_BOOL: return 'b';
      case T_ERR: return 'e';
      default: return 'blank';
    }
  }

  /** Formula text (no '=') or null. Shared-formula followers are translated on demand. */
  getFormula(r: number, c: number): string | null {
    const fid = this.cells.formulaId(r, c);
    if (fid === 0) return null;
    if (fid > 0) return this.formulas[fid - 1]?.text ?? null;
    const g = this.sharedGroups[-fid - 1];
    return g ? translateFormula(g.text, r - g.row, c - g.col) : null;
  }

  getFormulaRec(r: number, c: number): FormulaRec | undefined {
    const fid = this.cells.formulaId(r, c);
    return fid > 0 ? this.formulas[fid - 1] : undefined;
  }

  /** Rich runs when the cell holds a rich string. */
  getRich(r: number, c: number): RichRun[] | undefined {
    return this.cells.type(r, c) === T_STR ? this.ctx.strings.runs(this.cells.payload(r, c)) : undefined;
  }

  /** Cell format index stored on the cell (0 when none). */
  getCellStyle(r: number, c: number): number {
    return this.cells.style(r, c);
  }

  /** Effective format index: cell, else row (customFormat), else column style. */
  getStyle(r: number, c: number): number {
    if (this.cells.type(r, c) !== T_EMPTY) return this.cells.style(r, c);
    const rp = this.rows.get(r);
    if (rp?.customFormat && rp.s) return rp.s;
    return this.cols.get(c)?.style ?? 0;
  }

  /** Snapshot object for one cell, or null when the cell does not exist. */
  getCell(r: number, c: number): Cell | null {
    const t = this.getType(r, c);
    if (t === null) return null;
    const cell: Cell = { v: this.getValue(r, c), s: this.cells.style(r, c), t };
    const f = this.getFormula(r, c);
    if (f !== null) cell.f = f;
    const rich = this.getRich(r, c);
    if (rich) cell.rich = rich;
    return cell;
  }

  /** Used extent (0-based, inclusive) or null for an empty sheet. */
  usedRange(): Range | null {
    const s = this.cells;
    s.recomputeBounds();
    if (s.maxRow < 0) return null;
    return { r1: 0, c1: 0, r2: s.maxRow, c2: s.maxCol };
  }

  /** Visit existing cells in a range, column-major. */
  forEachInRange(range: Range, fn: (r: number, c: number, v: Scalar) => void): void {
    this.cells.forEachInRange(range.r1, range.c1, range.r2, range.c2, (r, c, b, i) => fn(r, c, this.valueAt(b, i)));
  }

  /** Visit every existing cell row by row. */
  forEachCell(fn: (r: number, c: number) => void): void {
    this.cells.forEachRowMajor((r, c) => fn(r, c));
  }

  /** Visit every formula cell (row-major). */
  forEachFormula(fn: (r: number, c: number, formula: string) => void): void {
    this.cells.forEachRowMajor((r, c, b, i) => {
      if (b.f && b.f[i]) {
        const f = this.getFormula(r, c);
        if (f !== null) fn(r, c, f);
      }
    });
  }

  // ----- writing -----------------------------------------------------------------------------

  /** Set a constant value; removes any formula. null clears the value (keeps the style). */
  setValue(r: number, c: number, v: Scalar): void {
    this.cells.setFormulaId(r, c, 0);
    this.cells.setValue(r, c, ...this.encode(v));
    this.touch();
  }

  /** Store a formula's computed value without touching the formula. */
  setComputed(r: number, c: number, v: Scalar): void {
    const [t, n] = this.encode(v);
    const s = this.cells;
    const ct = s.type(r, c);
    if (ct === (t === T_EMPTY ? T_BLANK : t) && s.payload(r, c) === n) return;
    s.setValue(r, c, t, n);
    this.touch();
  }

  /** Set a formula (text without '=') and optionally its cached value. null removes the formula. */
  setFormula(r: number, c: number, formula: string | null, cached: Scalar = null): void {
    const s = this.cells;
    if (formula === null) {
      s.setFormulaId(r, c, 0);
      this.touch();
      return;
    }
    const fid = s.formulaId(r, c);
    const rec: FormulaRec = { text: formula.startsWith('=') ? formula.slice(1) : formula };
    if (fid > 0) {
      this.formulas[fid - 1] = rec;
    } else {
      this.formulas.push(rec);
      s.setFormulaId(r, c, this.formulas.length);
    }
    const [t, n] = this.encode(cached);
    s.setValue(r, c, t === T_EMPTY ? T_BLANK : t, n);
    this.touch();
  }

  setRichText(r: number, c: number, runs: RichRun[]): void {
    this.cells.setFormulaId(r, c, 0);
    this.cells.setValue(r, c, T_STR, this.ctx.strings.addRich(runs));
    this.touch();
  }

  setStyle(r: number, c: number, xf: number): void {
    if (this.cells.style(r, c) === xf && (xf !== 0 || this.cells.type(r, c) !== T_EMPTY)) return;
    this.cells.setStyle(r, c, xf);
    this.touch();
  }

  /** Set value/formula/style in one call; `undefined` fields are left unchanged. */
  setCell(r: number, c: number, cell: Partial<Cell>): void {
    if (cell.f !== undefined) this.setFormula(r, c, cell.f, cell.v ?? null);
    else if (cell.rich) this.setRichText(r, c, cell.rich);
    else if (cell.v !== undefined) this.setValue(r, c, cell.v);
    if (cell.s !== undefined) this.setStyle(r, c, cell.s);
  }

  /** Remove a cell completely (value, formula, style). */
  clearCell(r: number, c: number): void {
    if (this.cells.type(r, c) === T_EMPTY) return;
    this.cells.clear(r, c);
    this.cellAttrs.delete(r * 16384 + c);
    this.touch();
  }

  encode(v: Scalar): [number, number] {
    if (v === null || v === undefined) return [T_EMPTY, 0];
    switch (typeof v) {
      case 'number': return Number.isFinite(v) ? [T_NUM, v] : [T_ERR, errorIndex('#NUM!')];
      case 'string': return v === '' ? [T_STR, this.ctx.strings.intern('')] : [T_STR, this.ctx.strings.intern(v)];
      case 'boolean': return [T_BOOL, v ? 1 : 0];
      default: return [T_ERR, errorIndex((v as FormulaError).code)];
    }
  }

  /**
   * Convert all shared-formula followers into plain formulas (needed before structural edits, since
   * followers are defined relative to their master's position).
   */
  unshareFormulas(): void {
    if (!this.sharedGroups.length) return;
    this.cells.forEachRowMajor((r, c, b, i) => {
      const fid = b.f ? b.f[i]! : 0;
      if (fid < 0) {
        const text = this.getFormula(r, c) ?? '';
        this.formulas.push({ text });
        b.f![i] = this.formulas.length;
      } else if (fid > 0) {
        const rec = this.formulas[fid - 1];
        if (rec && rec.group !== undefined) this.formulas[fid - 1] = { text: rec.text };
      }
    });
    this.sharedGroups = [];
  }
}
