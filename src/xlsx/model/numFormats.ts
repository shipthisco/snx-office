/**
 * Built-in number format ids (not written in styles.xml) and a date-format classifier.
 * Formatting itself (value -> display text) belongs to src/xlsx/format.
 */

/** en-US built-in formats. Ids 27-36 and 50-58 are CJK locale formats; mapped to sensible equivalents. */
export const BUILTIN_NUM_FMTS: Readonly<Record<number, string>> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '"$"#,##0_);\\("$"#,##0\\)',
  6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
  7: '"$"#,##0.00_);\\("$"#,##0.00\\)',
  8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yyyy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yyyy h:mm',
  27: 'm/d/yyyy',
  28: 'm/d/yyyy',
  29: 'm/d/yyyy',
  30: 'm/d/yy',
  31: 'm/d/yyyy',
  32: 'h:mm:ss',
  33: 'h:mm:ss',
  34: 'h:mm:ss',
  35: 'h:mm:ss',
  36: 'm/d/yyyy',
  37: '#,##0_);(#,##0)',
  38: '#,##0_);[Red](#,##0)',
  39: '#,##0.00_);(#,##0.00)',
  40: '#,##0.00_);[Red](#,##0.00)',
  41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mm:ss.0',
  48: '##0.0E+0',
  49: '@',
  50: 'm/d/yyyy',
  51: 'm/d/yyyy',
  52: 'm/d/yyyy',
  53: 'm/d/yyyy',
  54: 'm/d/yyyy',
  55: 'm/d/yyyy',
  56: 'm/d/yyyy',
  57: 'm/d/yyyy',
  58: 'm/d/yyyy',
};

/** Ids that are always written by reference only (never as <numFmt>). */
export function isBuiltinId(id: number): boolean {
  return id < 164 && BUILTIN_NUM_FMTS[id] !== undefined;
}

/** Built-in id for a format code, if one exists (so writing "0.00" reuses id 2). */
export function builtinIdFor(code: string): number | undefined {
  for (const [id, c] of Object.entries(BUILTIN_NUM_FMTS)) {
    const n = +id;
    if ((n <= 22 || n >= 37) && n <= 49 && c === code) return n;
  }
  return undefined;
}

const dateCache = new Map<string, boolean>();

/** True when a format code shows a date and/or time (so the cell value is a date serial). */
export function isDateFormat(code: string): boolean {
  let v = dateCache.get(code);
  if (v === undefined) {
    v = computeIsDate(code);
    dateCache.set(code, v);
  }
  return v;
}

function computeIsDate(code: string): boolean {
  if (!code || code === 'General' || code === '@') return false;
  // Only the first section decides.
  let s = '';
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]!;
    if (ch === '"') {
      const j = code.indexOf('"', i + 1);
      i = j < 0 ? code.length : j;
    } else if (ch === '\\' || ch === '_' || ch === '*') {
      i++;
    } else if (ch === '[') {
      const j = code.indexOf(']', i + 1);
      const inner = code.slice(i + 1, j < 0 ? code.length : j).toLowerCase();
      if (/^(h+|m+|s+)$/.test(inner)) return true; // elapsed time
      i = j < 0 ? code.length : j;
    } else if (ch === ';') {
      break;
    } else {
      s += ch;
    }
  }
  return /[dmyhs]/i.test(s.replace(/AM\/PM|A\/P/gi, 'h').replace(/E[+-]/gi, ''));
}
