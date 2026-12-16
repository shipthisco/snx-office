/**
 * Function signatures for the formula hint (argument names follow Excel's documentation). Functions
 * not listed get a generic signature from their registered argument counts.
 */
import { getFunction, listFunctions } from '../../formula/functions';

const SIG: Record<string, string> = {
  SUM: 'number1, [number2], ...', SUMIF: 'range, criteria, [sum_range]', SUMIFS: 'sum_range, criteria_range1, criteria1, ...',
  SUMPRODUCT: 'array1, [array2], ...', AVERAGE: 'number1, [number2], ...', AVERAGEIF: 'range, criteria, [average_range]',
  AVERAGEIFS: 'average_range, criteria_range1, criteria1, ...', COUNT: 'value1, [value2], ...', COUNTA: 'value1, [value2], ...',
  COUNTBLANK: 'range', COUNTIF: 'range, criteria', COUNTIFS: 'criteria_range1, criteria1, ...', MIN: 'number1, [number2], ...',
  MAX: 'number1, [number2], ...', MINIFS: 'min_range, criteria_range1, criteria1, ...', MAXIFS: 'max_range, criteria_range1, criteria1, ...',
  MEDIAN: 'number1, [number2], ...', STDEV: 'number1, [number2], ...', VAR: 'number1, [number2], ...', LARGE: 'array, k', SMALL: 'array, k',
  RANK: 'number, ref, [order]', ROUND: 'number, num_digits', ROUNDUP: 'number, num_digits', ROUNDDOWN: 'number, num_digits',
  INT: 'number', MOD: 'number, divisor', ABS: 'number', POWER: 'number, power', SQRT: 'number', PI: '', RAND: '', RANDBETWEEN: 'bottom, top',
  CEILING: 'number, significance', FLOOR: 'number, significance', PRODUCT: 'number1, [number2], ...', SUBTOTAL: 'function_num, ref1, ...',
  IF: 'logical_test, [value_if_true], [value_if_false]', IFS: 'logical_test1, value_if_true1, ...', AND: 'logical1, [logical2], ...',
  OR: 'logical1, [logical2], ...', NOT: 'logical', XOR: 'logical1, [logical2], ...', IFERROR: 'value, value_if_error', IFNA: 'value, value_if_na',
  SWITCH: 'expression, value1, result1, [default_or_value2], ...',
  VLOOKUP: 'lookup_value, table_array, col_index_num, [range_lookup]', HLOOKUP: 'lookup_value, table_array, row_index_num, [range_lookup]',
  XLOOKUP: 'lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode]', INDEX: 'array, row_num, [column_num]',
  MATCH: 'lookup_value, lookup_array, [match_type]', XMATCH: 'lookup_value, lookup_array, [match_mode], [search_mode]',
  CHOOSE: 'index_num, value1, [value2], ...', OFFSET: 'reference, rows, cols, [height], [width]', INDIRECT: 'ref_text, [a1]',
  ROW: '[reference]', ROWS: 'array', COLUMN: '[reference]', COLUMNS: 'array',
  CONCAT: 'text1, [text2], ...', CONCATENATE: 'text1, [text2], ...', TEXTJOIN: 'delimiter, ignore_empty, text1, ...',
  LEFT: 'text, [num_chars]', RIGHT: 'text, [num_chars]', MID: 'text, start_num, num_chars', LEN: 'text', UPPER: 'text', LOWER: 'text',
  PROPER: 'text', TRIM: 'text', SUBSTITUTE: 'text, old_text, new_text, [instance_num]', REPLACE: 'old_text, start_num, num_chars, new_text',
  FIND: 'find_text, within_text, [start_num]', SEARCH: 'find_text, within_text, [start_num]', TEXT: 'value, format_text', VALUE: 'text',
  REPT: 'text, number_times', EXACT: 'text1, text2',
  DATE: 'year, month, day', TODAY: '', NOW: '', YEAR: 'serial_number', MONTH: 'serial_number', DAY: 'serial_number',
  WEEKDAY: 'serial_number, [return_type]', EDATE: 'start_date, months', EOMONTH: 'start_date, months', DATEDIF: 'start_date, end_date, unit',
  NETWORKDAYS: 'start_date, end_date, [holidays]', WORKDAY: 'start_date, days, [holidays]', DAYS: 'end_date, start_date',
  HOUR: 'serial_number', MINUTE: 'serial_number', SECOND: 'serial_number', TIME: 'hour, minute, second',
  PMT: 'rate, nper, pv, [fv], [type]', FV: 'rate, nper, pmt, [pv], [type]', PV: 'rate, nper, pmt, [fv], [type]',
  NPV: 'rate, value1, [value2], ...', IRR: 'values, [guess]', RATE: 'nper, pmt, pv, [fv], [type], [guess]', NPER: 'rate, pmt, pv, [fv], [type]',
  ISBLANK: 'value', ISNUMBER: 'value', ISTEXT: 'value', ISERROR: 'value', ISNA: 'value', ISERR: 'value', ISLOGICAL: 'value',
};

/** "SUM(number1, [number2], ...)" style signature split into argument names. */
export function signature(name: string): { name: string; args: string[] } | null {
  const up = name.toUpperCase();
  const known = SIG[up];
  if (known !== undefined) return { name: up, args: known ? known.split(', ') : [] };
  const def = getFunction(up);
  if (!def) return null;
  const args: string[] = [];
  const shown = Math.min(def.maxArgs, Math.max(def.minArgs, 1) + (def.maxArgs > def.minArgs ? 1 : 0), 4);
  for (let i = 0; i < shown; i++) args.push(i < def.minArgs ? `arg${i + 1}` : `[arg${i + 1}]`);
  if (def.maxArgs > shown) args.push('...');
  return { name: up, args };
}

let names: string[] | null = null;

/** Function names starting with `prefix` (case-insensitive), at most `limit`. */
export function completions(prefix: string, limit = 12): string[] {
  names ??= listFunctions();
  const p = prefix.toUpperCase();
  const out: string[] = [];
  for (const n of names) {
    if (n.startsWith(p)) {
      out.push(n);
      if (out.length >= limit) break;
    }
  }
  return out;
}
