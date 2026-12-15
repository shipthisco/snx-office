/**
 * Workbook: ordered sheets, shared string table, style table, theme, defined names. Implements the
 * formula engine's FormulaHost so src/formula can read and write cells without knowing the model.
 */
import type { CellAddress, FormulaHost, Scalar } from '../../formula/types';
import type { OpcPackage } from '../../core/zip';
import type { DefinedName, Range, ThemeColors } from './types';
import { Sheet, type RawElement } from './sheet';
import { StringTable } from './strings';
import { StyleSheet } from './styles';
import { DEFAULT_THEME } from './colors';
import { T_EMPTY } from './cellStore';

const INVALID_SHEET_CHARS = /[\\/?*[\]:]/;

/** Returns an English error message, or null when `name` is a valid sheet name. */
export function sheetNameError(name: string): string | null {
  if (!name.trim()) return 'Sheet name cannot be empty.';
  if (name.length > 31) return 'Sheet name cannot be longer than 31 characters.';
  if (INVALID_SHEET_CHARS.test(name)) return 'Sheet name cannot contain \\ / ? * [ ] or :';
  if (name.startsWith("'") || name.endsWith("'")) return 'Sheet name cannot start or end with an apostrophe.';
  return null;
}

export class Workbook implements FormulaHost {
  sheets: Sheet[] = [];
  readonly strings = new StringTable();
  styles: StyleSheet;
  theme: ThemeColors = DEFAULT_THEME;
  definedNames: DefinedName[] = [];
  /** workbookPr date1904: serials are counted from 1904-01-01. Values are stored as in the file. */
  date1904 = false;
  activeSheet = 0;
  /** calcPr fullCalcOnLoad: the file asks for a full recalculation when opened. */
  fullCalcOnLoad = false;

  /** Original package (null for a new workbook). The writer keeps every part it does not own. */
  pkg: OpcPackage | null = null;
  workbookPath = 'xl/workbook.xml';
  /** Original workbook.xml root tag and unmodelled children, for round-trip. */
  rootTag = '';
  raw: RawElement[] = [];
  /** Set when sheets/names/workbook properties changed (workbook.xml must be regenerated). */
  structureDirty = false;

  private byName: Map<string, Sheet> | null = null;

  constructor(styles?: StyleSheet) {
    this.styles = styles ?? StyleSheet.createDefault();
  }

  // ----- sheets ------------------------------------------------------------------------------

  /** A sheet by index or (case-insensitive) name, parsed if it was loaded lazily. */
  getSheet(key: number | string): Sheet | undefined {
    const s = typeof key === 'number' ? this.sheets[key] : this.nameMap().get(key.toLowerCase());
    return s?.ensureLoaded();
  }

  sheetIndex(name: string): number {
    const s = this.nameMap().get(name.toLowerCase());
    return s ? this.sheets.indexOf(s) : -1;
  }

  /** Parse every lazily loaded sheet. */
  loadAll(): void {
    for (const s of this.sheets) s.ensureLoaded();
  }

  uniqueSheetName(base = 'Sheet'): string {
    const names = this.nameMap();
    for (let i = this.sheets.length + 1; ; i++) {
      const n = `${base}${i}`;
      if (!names.has(n.toLowerCase())) return n;
    }
  }

  /** Create a sheet at `index` (default: end). Throws on an invalid or duplicate name. */
  addSheet(name?: string, index = this.sheets.length): Sheet {
    const n = name ?? this.uniqueSheetName();
    this.assertName(n);
    const s = new Sheet(n, this);
    s.sheetId = this.sheets.reduce((m, x) => Math.max(m, x.sheetId), 0) + 1;
    s.dirty = true;
    this.sheets.splice(index, 0, s);
    this.shiftLocalNames(index, 1);
    this.changed();
    return s;
  }

  removeSheet(index: number): Sheet {
    if (this.sheets.length <= 1) throw new Error('A workbook must contain at least one sheet.');
    const [s] = this.sheets.splice(index, 1);
    this.definedNames = this.definedNames.filter((d) => d.localSheetId !== index);
    this.shiftLocalNames(index + 1, -1);
    if (this.activeSheet >= this.sheets.length) this.activeSheet = this.sheets.length - 1;
    this.changed();
    return s!;
  }

  /** Put an existing sheet object back at `index` (undo of removeSheet / duplicate). */
  insertSheet(sheet: Sheet, index = this.sheets.length): void {
    if (this.nameMap().has(sheet.name.toLowerCase())) throw new Error('A sheet with this name already exists.');
    this.sheets.splice(index, 0, sheet);
    this.shiftLocalNames(index, 1);
    this.changed();
  }

  renameSheet(index: number, name: string): void {
    const s = this.sheets[index];
    if (!s || s.name === name) return;
    if (s.name.toLowerCase() !== name.toLowerCase()) this.assertName(name);
    else if (sheetNameError(name)) throw new Error(sheetNameError(name)!);
    s.name = name;
    this.changed();
  }

  moveSheet(from: number, to: number): void {
    if (from === to || !this.sheets[from]) return;
    const active = this.sheets[this.activeSheet];
    const [s] = this.sheets.splice(from, 1);
    this.sheets.splice(to, 0, s!);
    for (const d of this.definedNames) {
      if (d.localSheetId === undefined) continue;
      if (d.localSheetId === from) d.localSheetId = to;
      else if (from < to && d.localSheetId > from && d.localSheetId <= to) d.localSheetId--;
      else if (from > to && d.localSheetId >= to && d.localSheetId < from) d.localSheetId++;
    }
    if (active) this.activeSheet = this.sheets.indexOf(active);
    this.changed();
  }

  private assertName(name: string): void {
    const err = sheetNameError(name);
    if (err) throw new Error(err);
    if (this.nameMap().has(name.toLowerCase())) throw new Error('A sheet with this name already exists.');
  }

  private shiftLocalNames(from: number, delta: number): void {
    for (const d of this.definedNames) if (d.localSheetId !== undefined && d.localSheetId >= from) d.localSheetId += delta;
  }

  private changed(): void {
    this.byName = null;
    this.structureDirty = true;
  }

  private nameMap(): Map<string, Sheet> {
    if (!this.byName) {
      this.byName = new Map();
      for (const s of this.sheets) this.byName.set(s.name.toLowerCase(), s);
    }
    return this.byName;
  }

  // ----- defined names -----------------------------------------------------------------------

  /** Set (or with ref = null remove) a workbook- or sheet-scoped name. */
  setDefinedName(name: string, ref: string | null, localSheetId?: number): void {
    const i = this.definedNames.findIndex((d) => d.name.toLowerCase() === name.toLowerCase() && d.localSheetId === localSheetId);
    if (ref === null) {
      if (i >= 0) this.definedNames.splice(i, 1);
    } else if (i >= 0) this.definedNames[i] = { ...this.definedNames[i]!, ref };
    else this.definedNames.push({ name, ref, localSheetId });
    this.structureDirty = true;
  }

  // ----- FormulaHost -------------------------------------------------------------------------

  getValue(addr: CellAddress): Scalar {
    const s = this.getSheet(addr.sheet);
    return s ? s.getValue(addr.row, addr.col) : null;
  }

  /** FastFormulaHost: value without allocating an address object. */
  valueAt(sheet: string, row: number, col: number): Scalar {
    const s = this.getSheet(sheet);
    return s ? s.getValue(row, col) : null;
  }

  getFormula(addr: CellAddress): string | null {
    const s = this.getSheet(addr.sheet);
    return s ? s.getFormula(addr.row, addr.col) : null;
  }

  setComputed(addr: CellAddress, value: Scalar): void {
    const s = this.getSheet(addr.sheet);
    // Only formula cells hold computed values (guards against a stale graph entry during batch edits).
    if (s && s.cells.formulaId(addr.row, addr.col) !== 0) s.setComputed(addr.row, addr.col, value);
  }

  getUsedRange(sheet: string): { rows: number; cols: number } {
    const s = this.getSheet(sheet);
    if (!s) return { rows: 0, cols: 0 };
    return { rows: s.cells.maxRow + 1, cols: s.cells.maxCol + 1 };
  }

  sheetNames(): string[] {
    return this.sheets.map((s) => s.name);
  }

  getDefinedName(name: string): string | null {
    const n = name.toLowerCase();
    const d = this.definedNames.find((x) => x.localSheetId === undefined && x.name.toLowerCase() === n);
    return d ? d.ref : null;
  }

  forEachFormula(fn: (addr: CellAddress, formula: string) => void): void {
    for (const s of this.sheets) {
      s.ensureLoaded();
      const sheet = s.name;
      s.forEachFormula((row, col, f) => fn({ sheet, row, col }, f));
    }
  }

  /**
   * Bulk read (not part of the FormulaHost contract yet): visit non-empty values of a range without
   * allocating an address per cell. Column-major.
   */
  forEachValueInRange(sheet: string, range: Range, fn: (row: number, col: number, v: Scalar) => void): void {
    const s = this.getSheet(sheet);
    if (!s) return;
    s.cells.forEachInRange(range.r1, range.c1, range.r2, range.c2, (r, c, b, i) => {
      if (b.t[i] !== T_EMPTY) fn(r, c, s.valueAt(b, i));
    });
  }
}

/** A new workbook with one empty sheet ("Sheet1") and default styles. */
export function createEmptyWorkbook(): Workbook {
  const wb = new Workbook(StyleSheet.createDefault());
  wb.addSheet('Sheet1');
  wb.structureDirty = true;
  return wb;
}
