/** CSV/TSV export and import for one sheet. */
import type { Scalar } from '../model/types';
import type { Sheet } from '../model/sheet';
import type { Workbook } from '../model/workbook';
import { FormulaError } from '../../formula/types';

export interface CsvExportOptions {
  delimiter?: string;
  /** Line separator (default CRLF, as Excel writes). */
  eol?: string;
  /** Display formatter (number formats live in src/xlsx/format). Default: raw value text. */
  format?: (value: Scalar, row: number, col: number) => string;
}

export function scalarText(v: Scalar): string {
  if (v === null) return '';
  if (typeof v === 'number') {
    if (Number.isInteger(v)) return String(v);
    return String(+v.toPrecision(15));
  }
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v instanceof FormulaError) return v.code;
  return v;
}

function quote(s: string, delim: string): string {
  if (s.indexOf('"') >= 0 || s.indexOf(delim) >= 0 || s.indexOf('\n') >= 0 || s.indexOf('\r') >= 0) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
}

/** Serialise the used range of a sheet as CSV. */
export function sheetToCsv(sheet: Sheet, opts: CsvExportOptions = {}): string {
  sheet.ensureLoaded();
  const delim = opts.delimiter ?? ',';
  const eol = opts.eol ?? '\r\n';
  const fmt = opts.format ?? ((v: Scalar) => scalarText(v));
  const used = sheet.usedRange();
  if (!used) return '';
  const lines: string[] = [];
  let line: string[] = [];
  let curRow = -1;
  const pushRow = (): void => {
    lines.push(line.join(delim));
    line = [];
  };
  sheet.cells.forEachRowMajor(
    (r, c, b, i) => {
      while (line.length < c) line.push('');
      line.push(quote(fmt(sheet.valueAt(b, i), r, c), delim));
    },
    (r) => {
      if (curRow >= 0) pushRow();
      for (let k = curRow + 1; k < r; k++) lines.push('');
      curRow = r;
    }
  );
  if (curRow >= 0) pushRow();
  // Trim trailing empty fields per line? Excel keeps columns aligned; pad to used width.
  const width = used.c2 + 1;
  return lines.map((l) => {
    const n = l === '' ? 1 : countFields(l, delim);
    return n < width ? l + delim.repeat(width - n) : l;
  }).join(eol) + eol;
}

function countFields(line: string, delim: string): number {
  let n = 1;
  let q = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') q = !q;
    else if (!q && line.startsWith(delim, i)) n++;
  }
  return n;
}

/** Guess the delimiter from the first line: comma, semicolon or tab. */
export function detectDelimiter(text: string): string {
  const first = text.slice(0, text.search(/\r?\n|$/));
  let best = ',';
  let bestCount = 0;
  for (const d of [',', ';', '\t', '|']) {
    const c = countFields(first, d) - 1;
    if (c > bestCount) {
      best = d;
      bestCount = c;
    }
  }
  return best;
}

/** RFC 4180 parser: quoted fields, doubled quotes, embedded newlines, CRLF/LF. */
export function parseCsv(text: string, delimiter?: string): string[][] {
  if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
  const delim = delimiter ?? detectDelimiter(text);
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let i = 0;
  const n = text.length;
  let inQuotes = false;
  while (i < n) {
    const ch = text[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') { field += '"'; i += 2; continue; }
        inQuotes = false;
        i++;
        continue;
      }
      field += ch;
      i++;
      continue;
    }
    if (ch === '"' && field === '') { inQuotes = true; i++; continue; }
    if (text.startsWith(delim, i)) { row.push(field); field = ''; i += delim.length; continue; }
    if (ch === '\r' || ch === '\n') {
      row.push(field);
      rows.push(row);
      row = [];
      field = '';
      i += ch === '\r' && text[i + 1] === '\n' ? 2 : 1;
      continue;
    }
    field += ch;
    i++;
  }
  if (field !== '' || row.length) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

const NUM_RE = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/;

/** Typed value for imported text: numbers, booleans, else text. */
export function csvValue(s: string): Scalar {
  if (s === '') return null;
  const t = s.trim();
  if (NUM_RE.test(t)) return +t;
  const up = t.toUpperCase();
  if (up === 'TRUE') return true;
  if (up === 'FALSE') return false;
  return s;
}

/** Fill a sheet from CSV text starting at (row, col). Returns the number of rows written. */
export function importCsv(sheet: Sheet, text: string, opts: { delimiter?: string; row?: number; col?: number } = {}): number {
  sheet.ensureLoaded();
  const rows = parseCsv(text, opts.delimiter);
  const r0 = opts.row ?? 0;
  const c0 = opts.col ?? 0;
  for (let r = 0; r < rows.length; r++) {
    const cells = rows[r]!;
    for (let c = 0; c < cells.length; c++) {
      const v = csvValue(cells[c]!);
      if (v !== null) sheet.setValue(r0 + r, c0 + c, v);
    }
  }
  return rows.length;
}

/** A new workbook-sheet from CSV (adds a sheet named `name`). */
export function csvToSheet(wb: Workbook, text: string, name?: string): Sheet {
  const s = wb.addSheet(name);
  importCsv(s, text);
  return s;
}
