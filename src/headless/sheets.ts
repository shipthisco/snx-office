/**
 * Headless spreadsheet API: read and write XLSX/CSV without any UI or DOM, so it runs in Web Workers
 * and on the main thread alike. Import from '@shipthisco/snx-office/sheets'.
 */
import { readXlsx } from '../xlsx/io/reader';
import { writeXlsx } from '../xlsx/io/writer';
import { parseCsv } from '../xlsx/io/csv';
import { Workbook, createEmptyWorkbook } from '../xlsx/model/workbook';
import type { Sheet } from '../xlsx/model/sheet';
import { formatValue } from '../formula/numfmt';
import { FormulaError, type Scalar } from '../formula/types';

export type CellValue = string | number | boolean | Date | null | undefined;

export interface ReadRowsOptions {
  /** Sheet name or 0-based index. Default: the first sheet. */
  sheet?: string | number;
  /** false (default): values as the text Excel displays (number formats applied). true: raw numbers/booleans/strings. */
  raw?: boolean;
  /** Value for empty cells inside a row. Default '' . */
  defval?: CellValue;
  /** Keep rows whose cells are all empty. Default false. */
  blankrows?: boolean;
}

/** Names of the sheets in a workbook, in order. */
export function readSheetNames(data: ArrayBuffer | Uint8Array): string[] {
  return readXlsx(data).sheets.map((s) => s.name);
}

/**
 * Rows of one sheet as objects keyed by the first row's headers (like Excel's "Format as table"):
 * duplicate headers get _1, _2 suffixes; an empty header becomes __EMPTY, __EMPTY_1...
 */
export function readSheetRows(data: ArrayBuffer | Uint8Array, opts: ReadRowsOptions = {}): Record<string, CellValue>[] {
  const [header, ...body] = readSheetArrays(data, { ...opts, blankrows: true });
  if (!header) return [];
  const keys = uniqueHeaders(header.map((h) => (h == null ? '' : String(h))));
  const out: Record<string, CellValue>[] = [];
  for (const row of body) {
    const blank = row.every((v) => v === '' || v == null);
    if (blank && !opts.blankrows) continue;
    const obj: Record<string, CellValue> = {};
    keys.forEach((k, i) => {
      const v = row[i];
      obj[k] = v === undefined || v === null || v === '' ? (opts.defval !== undefined ? opts.defval : '') : v;
    });
    out.push(obj);
  }
  return out;
}

/** Rows of one sheet as arrays (no header handling). */
export function readSheetArrays(data: ArrayBuffer | Uint8Array, opts: ReadRowsOptions = {}): CellValue[][] {
  const wb = readXlsx(data);
  const sheet = wb.getSheet(opts.sheet ?? 0);
  if (!sheet) return [];
  return sheetArrays(wb, sheet, opts);
}

/** Parse CSV/TSV text (delimiter detected when omitted) into rows of strings. */
export function readCsvArrays(text: string, delimiter?: string): string[][] {
  return parseCsv(text, delimiter);
}

function sheetArrays(wb: Workbook, sheet: Sheet, opts: ReadRowsOptions): CellValue[][] {
  const used = sheet.usedRange();
  if (!used) return [];
  const defval = opts.defval !== undefined ? opts.defval : '';
  const rows: CellValue[][] = [];
  for (let r = 0; r <= used.r2; r++) {
    const row: CellValue[] = [];
    let any = false;
    for (let c = 0; c <= used.c2; c++) {
      const v = sheet.getValue(r, c);
      if (v === null || v === '') {
        row.push(defval);
        continue;
      }
      any = true;
      row.push(opts.raw ? rawValue(v) : displayText(wb, sheet, r, c, v));
    }
    if (any || opts.blankrows) rows.push(row);
  }
  return rows;
}

function rawValue(v: Scalar): CellValue {
  return v instanceof FormulaError ? v.code : v;
}

function displayText(wb: Workbook, sheet: Sheet, r: number, c: number, v: Scalar): string {
  if (v instanceof FormulaError) return v.code;
  const code = wb.styles.resolve(sheet.getStyle(r, c)).numFmt;
  return formatValue(v, code, { date1904: wb.date1904 }).text;
}

function uniqueHeaders(names: string[]): string[] {
  const seen = new Map<string, number>();
  return names.map((raw) => {
    const base = raw === '' ? '__EMPTY' : raw;
    const n = seen.get(base);
    seen.set(base, (n ?? -1) + 1);
    return n === undefined ? base : `${base}_${n + 1}`;
  });
}

// ---------------------------------------------------------------------------------------------
export interface SheetInput {
  name: string;
  /** Row-major values. Dates become Excel dates with dateFormat. */
  rows: CellValue[][];
  /** Make the first row bold. Default false. */
  boldHeader?: boolean;
  /** Column widths in characters, by column index. */
  colWidths?: number[];
}

export interface WriteOptions {
  /** Number format for Date values. Default 'yyyy-mm-dd'. */
  dateFormat?: string;
}

/** Build an .xlsx file from rows. */
export function writeWorkbook(sheets: SheetInput[], opts: WriteOptions = {}): Uint8Array {
  const wb = createEmptyWorkbook();
  const first = wb.sheets[0]!;
  const dateXf = wb.styles.derive(0, { numFmt: opts.dateFormat ?? 'yyyy-mm-dd' });
  const boldXf = wb.styles.derive(0, { font: { b: true } });
  sheets.forEach((input, i) => {
    const sheet = i === 0 ? first : wb.addSheet(input.name);
    if (i === 0 && input.name && input.name !== first.name) wb.renameSheet(0, input.name);
    input.rows.forEach((row, r) =>
      row.forEach((v, c) => {
        if (v === undefined || v === null || v === '') return;
        if (v instanceof Date) {
          sheet.setValue(r, c, dateToSerial(v));
          sheet.setStyle(r, c, dateXf);
        } else {
          sheet.setValue(r, c, v);
          if (r === 0 && input.boldHeader) sheet.setStyle(r, c, boldXf);
        }
      })
    );
    input.colWidths?.forEach((w, c) => {
      if (w) sheet.cols.set(c, { width: w, customWidth: true });
    });
  });
  return writeXlsx(wb);
}

/** Objects → rows with a header row (keys of all objects, first-seen order). */
export function objectsToRows(objects: Record<string, CellValue>[]): CellValue[][] {
  const keys: string[] = [];
  const seen = new Set<string>();
  for (const o of objects) for (const k of Object.keys(o)) if (!seen.has(k)) seen.add(k), keys.push(k);
  return [keys, ...objects.map((o) => keys.map((k) => o[k]))];
}

/** Local calendar date/time → 1900-system serial. */
export function dateToSerial(d: Date): number {
  const utc = Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes(), d.getSeconds(), d.getMilliseconds());
  return utc / 86400000 + 25569; // 25569 = serial of 1970-01-01 (includes Excel's 1900 leap-year bug)
}
