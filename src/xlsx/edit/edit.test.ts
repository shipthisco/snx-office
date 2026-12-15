import { describe, expect, it } from 'vitest';
import { FormulaError } from '../../formula/types';
import { MAX_ROW } from '../model';
import { parseInput, normalizeFormula } from './input';
import { parseTsv, toTsv, parseHtmlTable, clipToken, cssColor } from './clipboard';
import { extendSeries } from './fill';
import { changeDecimals, presetFor } from './formats';
import { sortPermutation, compareValues, currentRegion, passes, filterXml, parseFilterXml, detectHeader } from './sortFilter';
import { makeEnv } from './testUtil';
import { Transfer } from './transfer';
import { StructureOps } from './structure';
import { SortFilterOps } from './sortFilter';
import { dateToSerial } from '../../formula/dates';

describe('typed input', () => {
  it('detects numbers, percents, currency, thousands and negatives', () => {
    expect(parseInput('42')).toEqual({ kind: 'value', value: 42 });
    expect(parseInput('-3.5')).toEqual({ kind: 'value', value: -3.5 });
    expect(parseInput('12%')).toEqual({ kind: 'value', value: 0.12, numFmt: '0%' });
    expect(parseInput('1.5%')).toMatchObject({ value: 0.015, numFmt: '0.00%' });
    expect(parseInput('$1,234.50')).toMatchObject({ value: 1234.5, numFmt: '"$"#,##0.00_);\\("$"#,##0.00\\)' });
    expect(parseInput('1,000')).toMatchObject({ value: 1000, numFmt: '#,##0' });
    expect(parseInput('(25)')).toMatchObject({ value: -25 });
    expect(parseInput('1e3')).toMatchObject({ value: 1000, numFmt: '0.00E+00' });
  });

  it('keeps existing formats: implicit formats only for General cells', () => {
    expect(parseInput('12%', { currentFmt: '0.00' })).toEqual({ kind: 'value', value: 0.12 });
    expect(parseInput('123', { currentFmt: '@' })).toEqual({ kind: 'value', value: '123' });
  });

  it('parses dates and times to serials with a date format', () => {
    expect(parseInput('2024-03-01')).toEqual({ kind: 'value', value: dateToSerial(2024, 3, 1), numFmt: 'm/d/yyyy' });
    expect(parseInput('3/1/2024')).toMatchObject({ value: dateToSerial(2024, 3, 1), numFmt: 'm/d/yyyy' });
    const t = parseInput('13:30');
    expect(t).toMatchObject({ numFmt: 'h:mm' });
    expect((t as { value: number }).value).toBeCloseTo(13.5 / 24);
    expect(parseInput('1:30 PM')).toMatchObject({ numFmt: 'h:mm AM/PM' });
    expect(parseInput('2024-03-01 10:00')).toMatchObject({ numFmt: 'm/d/yyyy h:mm' });
    expect(parseInput('3/1/2024', { currentFmt: 'yyyy-mm-dd' })).toEqual({ kind: 'value', value: dateToSerial(2024, 3, 1) });
  });

  it('dates before 1900 (or before 1904 in a 1904 workbook) stay text', () => {
    expect(parseInput('1899-12-30')).toEqual({ kind: 'value', value: '1899-12-30' });
    expect(parseInput('12/31/1899')).toEqual({ kind: 'value', value: '12/31/1899' });
    expect(parseInput('0001-01-01')).toEqual({ kind: 'value', value: '0001-01-01' });
    expect(parseInput('1900-01-01')).toMatchObject({ value: 1 });
    expect(parseInput('1903-06-01', { date1904: true })).toEqual({ kind: 'value', value: '1903-06-01' });
    expect(parseInput('2024-01-15', { date1904: true })).toMatchObject({ value: 43844 });
  });

  it('booleans, errors, formulas, apostrophe text and plain text', () => {
    expect(parseInput('true')).toEqual({ kind: 'value', value: true });
    expect(parseInput('#N/A')).toEqual({ kind: 'value', value: new FormulaError('#N/A') });
    expect(parseInput('=sum(a1:b2')).toEqual({ kind: 'formula', formula: 'SUM(A1:B2)' });
    expect(parseInput('+A1*2')).toEqual({ kind: 'formula', formula: '+A1*2' });
    expect(parseInput("'00123")).toEqual({ kind: 'value', value: '00123', quotePrefix: true });
    expect(parseInput('hello world')).toEqual({ kind: 'value', value: 'hello world' });
    expect(parseInput('')).toEqual({ kind: 'empty' });
    expect(parseInput('=')).toEqual({ kind: 'value', value: '=' });
  });

  it('normalises formula text but leaves strings and sheet names alone', () => {
    expect(normalizeFormula('if(a1>0,"yes","no")')).toBe('IF(A1>0,"yes","no")');
    expect(normalizeFormula("'my sheet'!b2+1")).toBe("'my sheet'!B2+1");
  });
});

describe('clipboard formats', () => {
  it('round-trips TSV with quotes, tabs and newlines', () => {
    const rows = [['a', 'b\tc'], ['line1\nline2', 'say "hi"'], ['', '3']];
    expect(parseTsv(toTsv(rows))).toEqual(rows);
    expect(parseTsv('1\t2\r\n3\t4\r\n')).toEqual([['1', '2'], ['3', '4']]);
  });

  it('parses Excel-style HTML with classes, x:num, colspan and mso-number-format', () => {
    const html = `<html><head><style><!--.xl65{font-weight:700;mso-number-format:"0\\.00";background:#FFFF00}--></style></head>
      <body><table><tr><td class="xl65" x:num="1.5">1.50</td><td colspan="2" style="text-align:center;color:red">merged</td></tr>
      <tr><td>a<br>b</td><td>x</td><td>y</td></tr></table></body></html>`;
    const g = parseHtmlTable(html)!;
    expect(g.rows.length).toBe(2);
    expect(g.rows[0]![0]).toMatchObject({ text: '1.50', num: 1.5, style: { b: true, numFmt: '0.00', bg: 'FFFF00' } });
    expect(g.rows[0]![1]).toMatchObject({ text: 'merged', style: { align: 'center', color: 'FF0000' } });
    expect(g.merges).toEqual([{ r1: 0, c1: 1, r2: 0, c2: 2 }]);
    expect(g.rows[1]![0]!.text).toBe('a\nb');
    expect(g.rows[1]!.map((c) => c.text)).toEqual(['a\nb', 'x', 'y']);
  });

  it('reads Google Sheets data-sheets-value numbers and our own token', () => {
    const g = parseHtmlTable('<google-sheets-html-origin><table><tr><td data-sheets-value=\'{"1":3,"3":7}\'>7.00</td></tr></table>')!;
    expect(g.rows[0]![0]!.num).toBe(7);
    expect(clipToken('<table data-snx-clip="snx-1">')).toBe('snx-1');
    expect(cssColor('rgb(255, 0, 0)')).toBe('FF0000');
    expect(cssColor('#abc')).toBe('AABBCC');
  });
});

describe('fill series', () => {
  it('numbers: single copies, two or more extend the trend', () => {
    expect(extendSeries([5], false, 3)).toBeNull();
    expect(extendSeries([1, 3], false, 3)).toEqual([5, 7, 9]);
    expect(extendSeries([1, 3], false, 2, true)).toEqual([-1, -3]);
    expect(extendSeries([0.1, 0.2], false, 2)).toEqual([0.3, 0.4]);
  });
  it('dates step by day, month and year', () => {
    const d = dateToSerial(2024, 1, 31);
    expect(extendSeries([d], true, 2)).toEqual([d + 1, d + 2]);
    const m = [dateToSerial(2024, 1, 15), dateToSerial(2024, 2, 15)];
    expect(extendSeries(m, true, 2)).toEqual([dateToSerial(2024, 3, 15), dateToSerial(2024, 4, 15)]);
    const y = [dateToSerial(2020, 5, 1), dateToSerial(2021, 5, 1)];
    expect(extendSeries(y, true, 1)).toEqual([dateToSerial(2022, 5, 1)]);
  });
  it('names and numbered text', () => {
    expect(extendSeries(['Mon'], false, 3)).toEqual(['Tue', 'Wed', 'Thu']);
    expect(extendSeries(['november'], false, 3)).toEqual(['december', 'january', 'february']);
    expect(extendSeries(['Item 1'], false, 2)).toEqual(['Item 2', 'Item 3']);
    expect(extendSeries(['Q1', 'Q3'], false, 1)).toEqual(['Q5']);
    expect(extendSeries(['abc'], false, 2)).toBeNull();
  });
});

describe('number format helpers', () => {
  it('increase / decrease decimals', () => {
    expect(changeDecimals('General', 1, 3.14159)).toBe('0.000000');
    expect(changeDecimals('General', 1, 5)).toBe('0.0');
    expect(changeDecimals('0.00', 1)).toBe('0.000');
    expect(changeDecimals('0.0', -1)).toBe('0');
    expect(changeDecimals('#,##0', 1)).toBe('#,##0.0');
    expect(changeDecimals('0.00%', -1)).toBe('0.0%');
    expect(changeDecimals('"$"#,##0.00_);\\("$"#,##0.00\\)', 1)).toBe('"$"#,##0.000_);\\("$"#,##0.000\\)');
    expect(changeDecimals('m/d/yyyy', 1)).toBe('m/d/yyyy');
    expect(presetFor('0.00%')).toBe('percent');
  });
});

describe('sort and filter helpers', () => {
  it('orders numbers < text < booleans < errors, blanks last both ways', () => {
    const col = [3, 'b', null, true, 1, 'A', new FormulaError('#N/A')];
    expect(sortPermutation([col], [true])).toEqual([4, 0, 5, 1, 3, 6, 2]);
    expect(sortPermutation([col], [false])[6]).toBe(2);
    expect(compareValues('apple', 'Banana')).toBeLessThan(0);
  });
  it('filter predicates and XML round trip', () => {
    expect(passes({ values: new Set(['a', '']) }, 'a', 'a')).toBe(true);
    expect(passes({ values: new Set(['a']) }, 'b', 'b')).toBe(false);
    expect(passes({ conds: [{ op: 'gt', val: '5' }] }, '10', 10)).toBe(true);
    expect(passes({ conds: [{ op: 'contains', val: 'AM' }] }, 'Hamburg', 'Hamburg')).toBe(true);
    const st = { range: { r1: 0, c1: 2, r2: 9, c2: 4 }, cols: new Map([[3, { values: new Set(['x', '']) }], [4, { conds: [{ op: 'begins' as const, val: 'Ha' }, { op: 'lt' as const, val: '3' }], and: false }]]) };
    const xml = filterXml(st);
    expect(xml).toContain('colId="1"');
    const back = parseFilterXml(xml, 2);
    expect([...back.get(3)!.values!]).toEqual(expect.arrayContaining(['x', '']));
    expect(back.get(4)!.conds).toEqual([{ op: 'begins', val: 'Ha' }, { op: 'lt', val: '3' }]);
    expect(back.get(4)!.and).toBe(false);
  });
});

describe('model edits with undo', () => {
  it('typing values and formulas recalculates incrementally and undoes', () => {
    const e = makeEnv();
    e.ops.setEntry(0, 0, '2');
    e.ops.setEntry(1, 0, '3');
    e.ops.setEntry(2, 0, '=a1*a2');
    expect(e.sheet.getFormula(2, 0)).toBe('A1*A2');
    expect(e.sheet.getValue(2, 0)).toBe(6);
    e.ops.setEntry(0, 0, '10');
    expect(e.sheet.getValue(2, 0)).toBe(30);
    e.undo.undo();
    expect(e.sheet.getValue(0, 0)).toBe(2);
    expect(e.sheet.getValue(2, 0)).toBe(6);
    e.undo.redo();
    expect(e.sheet.getValue(2, 0)).toBe(30);
    e.ops.setEntry(3, 0, '12%');
    expect(e.wb.styles.resolve(e.sheet.getStyle(3, 0)).numFmt).toBe('0%');
    e.undo.undo();
    expect(e.sheet.getValue(3, 0)).toBeNull();
    expect(e.sheet.getStyle(3, 0)).toBe(0);
  });

  it('Ctrl+Enter fills a range, translating relative references', () => {
    const e = makeEnv();
    for (let r = 0; r < 3; r++) e.ops.setEntry(r, 0, String(r + 1));
    e.ops.setEntry(0, 1, '=A1*10', [{ r1: 0, c1: 1, r2: 2, c2: 1 }]);
    expect(e.sheet.getFormula(2, 1)).toBe('A3*10');
    expect(e.sheet.getValue(2, 1)).toBe(30);
  });

  it('formatting whole columns stores the column style and undoes', () => {
    const e = makeEnv();
    e.ops.setEntry(5, 1, 'x');
    e.ops.applyPatch([{ r1: 0, c1: 1, r2: MAX_ROW, c2: 1 }], { font: { b: true } });
    expect(e.wb.styles.resolve(e.sheet.cols.get(1)!.style!).font.b).toBe(true);
    expect(e.wb.styles.resolve(e.sheet.getStyle(5, 1)).font.b).toBe(true);
    expect(e.wb.styles.resolve(e.sheet.getStyle(99999, 1)).font.b).toBe(true);
    e.undo.undo();
    expect(e.sheet.cols.get(1)).toBeUndefined();
    expect(e.wb.styles.resolve(e.sheet.getStyle(5, 1)).font.b).toBeFalsy();
  });

  it('delete clears contents, keeps formats; merge keeps top-left; unmerge', () => {
    const e = makeEnv();
    e.ops.setEntry(0, 0, 'a');
    e.ops.setEntry(0, 1, 'b');
    e.ops.applyPatch([{ r1: 0, c1: 0, r2: 0, c2: 1 }], { font: { i: true } });
    e.ops.merge([{ r1: 0, c1: 0, r2: 0, c2: 1 }], true);
    expect(e.sheet.merges.size).toBe(1);
    expect(e.sheet.getValue(0, 1)).toBeNull();
    e.undo.undo();
    expect(e.sheet.merges.size).toBe(0);
    expect(e.sheet.getValue(0, 1)).toBe('b');
    e.ops.clearContents([{ r1: 0, c1: 0, r2: 0, c2: 1 }]);
    expect(e.sheet.getValue(0, 0)).toBeNull();
    expect(e.wb.styles.resolve(e.sheet.getStyle(0, 0)).font.i).toBe(true);
  });

  it('insert/delete rows shifts cells and formulas, and undo restores them exactly', () => {
    const e = makeEnv();
    const st = new StructureOps(e.ctx, e.ops, () => undefined);
    for (let r = 0; r < 5; r++) e.ops.setEntry(r, 0, String(r + 1));
    e.ops.setEntry(6, 0, '=SUM(A1:A5)');
    e.ops.setEntry(6, 1, '=A3');
    st.insert('row', 2, 2);
    expect(e.sheet.getValue(4, 0)).toBe(3);
    expect(e.sheet.getFormula(8, 0)).toBe('SUM(A1:A7)');
    expect(e.sheet.getFormula(8, 1)).toBe('A5');
    e.undo.undo();
    expect(e.sheet.getFormula(6, 0)).toBe('SUM(A1:A5)');
    expect(e.sheet.getValue(2, 0)).toBe(3);
    st.remove('row', 2, 1);
    expect(e.sheet.getFormula(5, 1)).toBe('#REF!');
    expect(e.sheet.getValue(5, 0)).toBe(12);
    e.undo.undo();
    expect(e.sheet.getFormula(6, 1)).toBe('A3');
    expect(e.sheet.getValue(2, 0)).toBe(3);
    expect(e.sheet.getValue(6, 0)).toBe(15);
    e.ops.setEntry(2, 0, '100');
    expect(e.sheet.getValue(6, 0)).toBe(112);
  });

  it('sheet add / rename (formulas follow) / delete / duplicate with undo', () => {
    const e = makeEnv();
    const st = new StructureOps(e.ctx, e.ops, () => undefined);
    const s2 = st.addSheet()!;
    s2.setValue(0, 0, 5);
    e.ops.setEntry(0, 0, '=Sheet2!A1*2');
    expect(e.sheet.getValue(0, 0)).toBe(10);
    expect(st.renameSheet(1, 'Data Sheet')).toBeNull();
    expect(e.sheet.getFormula(0, 0)).toBe("'Data Sheet'!A1*2");
    expect(st.renameSheet(1, 'bad/name')).toMatch(/cannot contain/);
    e.undo.undo();
    expect(e.sheet.getFormula(0, 0)).toBe('Sheet2!A1*2');
    const copy = st.duplicateSheet(0)!;
    expect(copy.name).toBe('Sheet1 (2)');
    expect(copy.getFormula(0, 0)).toBe('Sheet2!A1*2');
    expect(e.wb.sheets.length).toBe(3);
    st.deleteSheet(1);
    expect(e.wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'Sheet2']);
    e.undo.undo();
    expect(e.wb.sheets.map((s) => s.name)).toEqual(['Sheet1', 'Sheet1 (2)', 'Sheet2']);
  });
});

describe('clipboard and fill operations', () => {
  it('internal copy/paste translates formulas and keeps styles; cut moves', () => {
    const e = makeEnv();
    const tr = new Transfer(e.ctx, e.ops);
    e.ops.setEntry(0, 0, '1');
    e.ops.setEntry(0, 1, '=A1+1');
    e.ops.applyPatch([{ r1: 0, c1: 1, r2: 0, c2: 1 }], { font: { b: true } });
    e.view.setSelection({ ranges: [{ r1: 0, c1: 0, r2: 0, c2: 1 }], active: { row: 0, col: 0 }, anchor: { row: 0, col: 0 } });
    const data = tr.copy(false)!;
    expect(data.text).toBe('1\t2\n');
    e.view.setSelection({ ranges: [{ r1: 3, c1: 0, r2: 3, c2: 0 }], active: { row: 3, col: 0 }, anchor: { row: 3, col: 0 } });
    tr.paste(data);
    expect(e.sheet.getFormula(3, 1)).toBe('A4+1');
    expect(e.sheet.getValue(3, 1)).toBe(2);
    expect(e.wb.styles.resolve(e.sheet.getStyle(3, 1)).font.b).toBe(true);
    e.undo.undo();
    expect(e.sheet.getValue(3, 1)).toBeNull();
    // Values only
    tr.paste(data, true);
    expect(e.sheet.getFormula(3, 1)).toBeNull();
    expect(e.sheet.getValue(3, 1)).toBe(2);
    // Cut
    e.view.setSelection({ ranges: [{ r1: 0, c1: 0, r2: 0, c2: 1 }], active: { row: 0, col: 0 }, anchor: { row: 0, col: 0 } });
    const cut = tr.copy(true)!;
    e.view.setSelection({ ranges: [{ r1: 9, c1: 3, r2: 9, c2: 3 }], active: { row: 9, col: 3 }, anchor: { row: 9, col: 3 } });
    tr.paste(cut);
    expect(e.sheet.getValue(0, 0)).toBeNull();
    // references inside the moved block follow it (Excel)
    expect(e.sheet.getFormula(9, 4)).toBe('D10+1');
    expect(e.sheet.getValue(9, 4)).toBe(2);
  });

  it('external TSV and HTML paste parse values and styles', () => {
    const e = makeEnv();
    const tr = new Transfer(e.ctx, e.ops);
    tr.paste({ text: 'Name\tQty\nBolt\t1,200\nNut\t15%\n' });
    expect(e.sheet.getValue(1, 1)).toBe(1200);
    expect(e.sheet.getValue(2, 1)).toBe(0.15);
    e.view.setSelection({ ranges: [{ r1: 5, c1: 0, r2: 5, c2: 0 }], active: { row: 5, col: 0 }, anchor: { row: 5, col: 0 } });
    tr.paste({ html: '<table><tr><td style="font-weight:bold;background:#ff0">Hi</td><td x:num="3">3.00</td></tr></table>', text: 'Hi\t3.00' });
    expect(e.sheet.getValue(5, 0)).toBe('Hi');
    expect(e.wb.styles.resolve(e.sheet.getStyle(5, 0)).font.b).toBe(true);
    expect(e.sheet.getValue(5, 1)).toBe(3);
  });

  it('fill handle: series, copy, formulas; shrink clears', () => {
    const e = makeEnv();
    const tr = new Transfer(e.ctx, e.ops);
    e.ops.setEntry(0, 0, '1');
    e.ops.setEntry(1, 0, '2');
    e.ops.setEntry(0, 1, '=A1*2');
    tr.fill({ r1: 0, c1: 0, r2: 1, c2: 0 }, { r1: 0, c1: 0, r2: 4, c2: 0 });
    expect([2, 3, 4].map((r) => e.sheet.getValue(r, 0))).toEqual([3, 4, 5]);
    tr.fill({ r1: 0, c1: 1, r2: 0, c2: 1 }, { r1: 0, c1: 1, r2: 4, c2: 1 });
    expect(e.sheet.getFormula(4, 1)).toBe('A5*2');
    expect(e.sheet.getValue(4, 1)).toBe(10);
    tr.fill({ r1: 0, c1: 0, r2: 4, c2: 0 }, { r1: 0, c1: 0, r2: 2, c2: 0 });
    expect(e.sheet.getValue(3, 0)).toBeNull();
    e.undo.undo();
    expect(e.sheet.getValue(3, 0)).toBe(4);
  });
});

describe('sort / filter operations', () => {
  it('sorts with a header, moves formulas, undoes; filters hide rows and write XML', () => {
    const e = makeEnv();
    const sf = new SortFilterOps(e.ctx, e.ops);
    const rows = [['City', 'N'], ['Oslo', '3'], ['Berlin', '1'], ['', '7'], ['Amsterdam', '2']];
    rows.forEach((r, i) => r.forEach((v, j) => v && e.ops.setEntry(i, j, v)));
    e.ops.applyPatch([{ r1: 0, c1: 0, r2: 0, c2: 1 }], { font: { b: true } });
    e.ops.setEntry(1, 2, '=B2*10');
    const region = currentRegion(e.sheet, 2, 1);
    expect(region).toEqual({ r1: 0, c1: 0, r2: 4, c2: 2 });
    expect(detectHeader(e.sheet, region)).toBe(true);
    sf.sort(region, [{ col: 0, asc: true }], true);
    expect([1, 2, 3, 4].map((r) => e.sheet.getValue(r, 0))).toEqual(['Amsterdam', 'Berlin', 'Oslo', null]);
    expect(e.sheet.getFormula(3, 2)).toBe('B4*10');
    expect(e.sheet.getValue(3, 2)).toBe(30);
    e.undo.undo();
    expect(e.sheet.getValue(1, 0)).toBe('Oslo');
    sf.toggleFilter(region);
    expect(e.sheet.autoFilter?.ref).toBe('A1:C5');
    sf.setColumnFilter(1, { conds: [{ op: 'ge', val: '2' }] });
    expect(e.sheet.rows.get(2)?.hidden).toBe(true);
    expect(e.sheet.rows.get(1)?.hidden).toBeFalsy();
    expect(e.sheet.autoFilter!.inner).toContain('greaterThanOrEqual');
    e.undo.undo();
    expect(e.sheet.rows.get(2)?.hidden).toBeFalsy();
    e.undo.redo();
    sf.toggleFilter(null);
    expect(e.sheet.autoFilter).toBeNull();
    expect(e.sheet.rows.get(2)?.hidden).toBeFalsy();
  });
});
