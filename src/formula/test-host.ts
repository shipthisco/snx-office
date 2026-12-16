/**
 * In-memory FormulaHost for unit tests (also used by the function-library tests).
 *
 *   const wb = new TestWorkbook();          // sheets: Sheet1 (add more with wb.addSheet)
 *   wb.set('A1', 2); wb.set('A2', '=A1*3');  // strings starting with '=' are formulas
 *   wb.engine.rebuild();  // or use wb.edit() which calls engine.setCell
 *   wb.get('A2')          // -> 6
 *   wb.calc('SUM(A1:A2)') // one-off evaluation at Sheet1!A1 -> 8
 */
import type { CellAddress, Scalar } from './types';
import { FormulaError } from './types';
import { FormulaEngine, type FastFormulaHost } from './engine';
import { a1, colToLetters } from './refs';

interface CellRec {
  value: Scalar;
  formula: string | null;
}

export class TestHost implements FastFormulaHost {
  readonly sheets = new Map<string, Map<number, CellRec>>();
  readonly used = new Map<string, { rows: number; cols: number }>();
  readonly names = new Map<string, string>();
  /** Count of setComputed calls (to assert incremental recalculation). */
  computeCount = 0;

  constructor(sheetNames: string[] = ['Sheet1']) {
    for (const n of sheetNames) this.addSheet(n);
  }

  addSheet(name: string): void {
    this.sheets.set(name, new Map());
    this.used.set(name, { rows: 0, cols: 0 });
  }

  renameSheet(oldName: string, newName: string): void {
    const names = [...this.sheets.keys()];
    const next = new Map<string, Map<number, CellRec>>();
    for (const n of names) next.set(n === oldName ? newName : n, this.sheets.get(n) as Map<number, CellRec>);
    this.sheets.clear();
    for (const [k, v] of next) this.sheets.set(k, v);
    this.used.set(newName, this.used.get(oldName) ?? { rows: 0, cols: 0 });
    this.used.delete(oldName);
  }

  private sheetMap(sheet: string): Map<number, CellRec> | undefined {
    const m = this.sheets.get(sheet);
    if (m) return m;
    for (const [k, v] of this.sheets) if (k.toLowerCase() === sheet.toLowerCase()) return v;
    return undefined;
  }

  /** Set a raw value, or a formula when text starts with '='. Does not recalc. */
  setRaw(addr: CellAddress, input: Scalar): void {
    let m = this.sheetMap(addr.sheet);
    if (!m) {
      this.addSheet(addr.sheet);
      m = this.sheets.get(addr.sheet) as Map<number, CellRec>;
    }
    const key = addr.row * 16384 + addr.col;
    if (input === null) {
      m.delete(key);
      return;
    }
    if (typeof input === 'string' && input.startsWith('=') && input.length > 1)
      m.set(key, { value: null, formula: input.slice(1) });
    else m.set(key, { value: input, formula: null });
    const u = this.used.get(addr.sheet) ?? { rows: 0, cols: 0 };
    this.used.set(addr.sheet, { rows: Math.max(u.rows, addr.row + 1), cols: Math.max(u.cols, addr.col + 1) });
  }

  getValue(addr: CellAddress): Scalar {
    return this.valueAt(addr.sheet, addr.row, addr.col);
  }

  valueAt(sheet: string, row: number, col: number): Scalar {
    const rec = this.sheetMap(sheet)?.get(row * 16384 + col);
    return rec ? rec.value : null;
  }

  getFormula(addr: CellAddress): string | null {
    return this.sheetMap(addr.sheet)?.get(addr.row * 16384 + addr.col)?.formula ?? null;
  }

  setComputed(addr: CellAddress, value: Scalar): void {
    this.computeCount++;
    const rec = this.sheetMap(addr.sheet)?.get(addr.row * 16384 + addr.col);
    if (rec) rec.value = value;
  }

  getUsedRange(sheet: string): { rows: number; cols: number } {
    for (const [k, v] of this.used) if (k.toLowerCase() === sheet.toLowerCase()) return v;
    return { rows: 0, cols: 0 };
  }

  sheetNames(): string[] {
    return [...this.sheets.keys()];
  }

  getDefinedName(name: string): string | null {
    return this.names.get(name.toUpperCase()) ?? null;
  }

  forEachFormula(fn: (addr: CellAddress, formula: string) => void): void {
    for (const [sheet, m] of this.sheets)
      for (const [key, rec] of m) if (rec.formula !== null) fn({ sheet, row: Math.floor(key / 16384), col: key % 16384 }, rec.formula);
  }
}

/** TestHost + FormulaEngine with A1-string conveniences. */
export class TestWorkbook {
  readonly host: TestHost;
  readonly engine: FormulaEngine;

  constructor(sheetNames: string[] = ['Sheet1']) {
    this.host = new TestHost(sheetNames);
    this.engine = new FormulaEngine(this.host);
  }

  /** Set cells without recalculating (call engine.rebuild() after a batch). Accepts a map of A1 -> input. */
  set(ref: string | Record<string, Scalar>, input?: Scalar): this {
    if (typeof ref === 'string') this.host.setRaw(a1(ref), input ?? null);
    else for (const [k, v] of Object.entries(ref)) this.host.setRaw(a1(k), v);
    return this;
  }

  /** Set a cell and recalc incrementally; returns the changed addresses as A1 text (with sheet). */
  edit(ref: string, input: Scalar): string[] {
    const addr = a1(ref);
    this.host.setRaw(addr, input);
    return this.engine.setCell(addr).map((c) => `${c.sheet}!${colToLetters(c.col)}${c.row + 1}`);
  }

  /** Value of a cell; errors are returned as their code string for easy assertions. */
  get(ref: string): Scalar | string {
    const v = this.host.getValue(a1(ref));
    return v instanceof FormulaError ? v.code : v;
  }

  /** Evaluate a formula at Sheet1!A1 (or `at`); errors become code strings, arrays stay arrays. */
  calc(formula: string, at = 'Sheet1!A1'): Scalar | string | (Scalar | string)[][] {
    const v = this.engine.evaluate(formula, a1(at));
    if (Array.isArray(v)) return v.map((r) => r.map((x) => (x instanceof FormulaError ? x.code : x)));
    return v instanceof FormulaError ? v.code : v;
  }

  defineName(name: string, ref: string): this {
    this.host.names.set(name.toUpperCase(), ref);
    return this;
  }
}

