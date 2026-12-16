/** Text helpers shared by the formula bar, the in-cell editor and find. */
import type { Sheet, Workbook, Range } from '../model';
import { FormulaError } from '../../formula/types';
import { formatValue } from '../../formula/numfmt';
import { parseRange } from '../model';

/** The text Excel shows in the formula bar for a cell (formula, or the editable form of the value). */
export function editText(sheet: Sheet, row: number, col: number, date1904 = false): string {
  const f = sheet.getFormula(row, col);
  if (f !== null) return '=' + f;
  const v = sheet.getValue(row, col);
  if (v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  if (v instanceof FormulaError) return v.code;
  if (typeof v === 'string') {
    const st = sheet.ctx.styles.resolve(sheet.getStyle(row, col));
    return st.quotePrefix ? "'" + v : v;
  }
  const xf = sheet.getStyle(row, col);
  const styles = sheet.ctx.styles;
  if (styles.isDate(xf)) {
    const frac = v - Math.floor(v);
    const code = v < 1 ? 'h:mm:ss' : frac ? 'm/d/yyyy h:mm:ss' : 'm/d/yyyy';
    return formatValue(v, code, { date1904 }).text;
  }
  const code = styles.resolve(xf).numFmt;
  if (code.includes('%') && !code.includes('"%')) return String(+(v * 100).toPrecision(15)) + '%';
  return String(+v.toPrecision(15));
}

/** Resolve a name-box entry ("B7", "A1:C9", "Sheet2!A1", a defined name) to a sheet index + range. */
export function resolveAddress(wb: Workbook, activeSheet: number, text: string): { sheet: number; range: Range } | null {
  let t = text.trim();
  if (!t) return null;
  let sheet = activeSheet;
  const name = wb.definedNames.find((d) => d.name.toLowerCase() === t.toLowerCase() && (d.localSheetId === undefined || d.localSheetId === activeSheet));
  if (name) t = name.ref.split(',')[0]!.trim();
  const bang = t.lastIndexOf('!');
  if (bang > 0) {
    let sn = t.slice(0, bang);
    if (sn.startsWith("'") && sn.endsWith("'")) sn = sn.slice(1, -1).replace(/''/g, "'");
    const i = wb.sheetIndex(sn);
    if (i < 0) return null;
    sheet = i;
    t = t.slice(bang + 1);
  }
  const range = parseRange(t.replace(/\$/g, ''));
  return range ? { sheet, range } : null;
}
