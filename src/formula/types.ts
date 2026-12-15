/**
 * Contract between the formula engine (src/formula) and the workbook model (src/xlsx).
 * The engine never imports src/xlsx; the workbook implements FormulaHost.
 */

/** Excel error values. */
export type FormulaErrorCode = '#DIV/0!' | '#N/A' | '#NAME?' | '#NULL!' | '#NUM!' | '#REF!' | '#VALUE!' | '#SPILL!' | '#CALC!' | '#CIRC!';

export class FormulaError {
  constructor(public readonly code: FormulaErrorCode) {}
  toString(): string {
    return this.code;
  }
}

/** A scalar cell value as the engine sees it. null = blank. Dates are serial numbers (1900 system). */
export type Scalar = number | string | boolean | FormulaError | null;

/** 0-based coordinates. */
export interface CellAddress {
  sheet: string;
  row: number;
  col: number;
}

export interface RangeAddress {
  sheet: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

export interface FormulaHost {
  /** Current value of a cell (the computed value for formula cells). */
  getValue(addr: CellAddress): Scalar;
  /** Formula text without the leading '=' or null. */
  getFormula(addr: CellAddress): string | null;
  /** Store a computed value for a formula cell (engine → model). */
  setComputed(addr: CellAddress, value: Scalar): void;
  /** Used extent of a sheet, to clamp whole-column/row references (A:A, 1:1). */
  getUsedRange(sheet: string): { rows: number; cols: number };
  /** Sheet names in order; used to validate references. */
  sheetNames(): string[];
  /** Defined names: name -> reference text like "Sheet1!$A$1:$B$4" (scope: workbook). */
  getDefinedName(name: string): string | null;
  /** Iterate over every formula cell (for the initial build of the dependency graph). */
  forEachFormula(fn: (addr: CellAddress, formula: string) => void): void;
  /** The workbook uses the 1904 date system (serial 0 = 1904-01-01); date functions follow it. */
  readonly date1904?: boolean;
}

/**
 * The engine API src/xlsx uses:
 *   const engine = new FormulaEngine(host);
 *   engine.rebuild();                       // parse all formulas, build dep graph, compute everything
 *   engine.setCell(addr)                    // after the model changed a cell's value or formula; recalcs dependents; returns changed addresses
 *   engine.evaluate('SUM(A1:A3)', at)       // one-off evaluation (formula bar preview, conditional formatting)
 *   engine.adjustForInsert/Delete(...)      // shift references when rows/cols are inserted/deleted; returns rewritten formulas
 *   engine.renameSheet(old, new)
 */
export interface FormulaEngineApi {
  rebuild(opts?: { trustCached?: boolean }): CellAddress[];
  setCell(addr: CellAddress): CellAddress[];
  evaluate(formula: string, at: CellAddress): Scalar | Scalar[][];
  /** Insert (count > 0) or delete (count < 0) rows/cols at index on sheet; returns formulas that must be rewritten in the model. */
  shift(sheet: string, axis: 'row' | 'col', index: number, count: number): { addr: CellAddress; formula: string }[];
  renameSheet(oldName: string, newName: string): { addr: CellAddress; formula: string }[];
  /** Translate a formula for copy/fill from one cell to another (relative refs move). */
  translate(formula: string, from: CellAddress, to: CellAddress): string;
}
