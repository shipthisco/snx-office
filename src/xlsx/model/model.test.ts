import { describe, expect, it } from 'vitest';
import { addFuturePrefixes, cellRef, colIndex, colName, parseCellRef, parseRange, parseSqref, stripFuturePrefixes, translateFormula } from './refs';
import { CellStore, T_NUM, T_STR } from './cellStore';
import { StyleSheet } from './styles';
import { MergeIndex } from './merges';
import { applyTint, ColorResolver } from './colors';
import { isDateFormat } from './numFormats';
import { createEmptyWorkbook, sheetNameError } from './workbook';
import { deleteCols, deleteRows, insertCols, insertRows, shiftSpan } from './structure';
import { FormulaError } from '../../formula/types';

describe('refs', () => {
  it('converts columns and refs', () => {
    expect(colName(0)).toBe('A');
    expect(colName(25)).toBe('Z');
    expect(colName(26)).toBe('AA');
    expect(colName(16383)).toBe('XFD');
    expect(colIndex('XFD')).toBe(16383);
    expect(parseCellRef('$B$12')).toEqual({ row: 11, col: 1 });
    expect(parseCellRef('B0')).toBeNull();
    expect(cellRef(0, 27)).toBe('AB1');
    expect(parseRange('C3:A1')).toEqual({ r1: 0, c1: 0, r2: 2, c2: 2 });
    expect(parseRange('B:C')).toMatchObject({ r1: 0, c1: 1, c2: 2 });
    expect(parseSqref('A1 B2:C3')).toHaveLength(2);
  });

  it('translates relative references only', () => {
    expect(translateFormula('A1*$B$1+SUM(A$1:A3)', 2, 1)).toBe('B3*$B$1+SUM(B$1:B5)');
    expect(translateFormula('Sheet2!A1+\'My Sheet\'!B2', 1, 0)).toBe('Sheet2!A2+\'My Sheet\'!B3');
    expect(translateFormula('"A1"&A1', 1, 0)).toBe('"A1"&A2');
    expect(translateFormula('LOG10(A1)+ATAN2(1,2)', 1, 0)).toBe('LOG10(A2)+ATAN2(1,2)');
    expect(translateFormula('SUM(A:A)+SUM(2:3)+SUM($C:$C)', 1, 1)).toBe('SUM(B:B)+SUM(3:4)+SUM($C:$C)');
    expect(translateFormula('A1', -1, 0)).toBe('#REF!');
    expect(translateFormula('1E+10+A1+TRUE', 1, 0)).toBe('1E+10+A2+TRUE');
    expect(translateFormula('Table1[Col1]+A1', 1, 0)).toBe('Table1[Col1]+A2');
  });

  it('handles _xlfn prefixes', () => {
    expect(stripFuturePrefixes('_xlfn.XLOOKUP(1,A:A,B:B)&"_xlfn."')).toBe('XLOOKUP(1,A:A,B:B)&"_xlfn."');
    expect(addFuturePrefixes('IFS(A1>1,1)+SUM(A1)+"IFS(" & _xlfn.CONCAT(1)')).toBe('_xlfn.IFS(A1>1,1)+SUM(A1)+"IFS(" & _xlfn.CONCAT(1)');
    expect(addFuturePrefixes('FILTER(A1:A3,A1:A3>1)')).toBe('_xlfn._xlws.FILTER(A1:A3,A1:A3>1)');
  });
});

describe('CellStore', () => {
  it('stores sparse cells cheaply and iterates in order', () => {
    const s = new CellStore();
    s.setValue(1_000_000, 3, T_NUM, 7);
    s.setValue(5, 3, T_NUM, 1);
    s.setValue(5, 1, T_STR, 0);
    expect(s.type(1_000_000, 3)).toBe(T_NUM);
    expect(s.payload(1_000_000, 3)).toBe(7);
    expect(s.cols[3]!.blocks.filter(Boolean)).toHaveLength(2);
    const seen: string[] = [];
    s.forEachRowMajor((r, c) => seen.push(`${r}:${c}`));
    expect(seen).toEqual(['5:1', '5:3', '1000000:3']);
  });

  it('keeps styled empty cells as blank and clears them', () => {
    const s = new CellStore();
    s.setStyle(2, 2, 5);
    expect(s.type(2, 2)).toBe(1);
    s.setValue(2, 2, T_NUM, 3);
    s.setValue(2, 2, 0, 0);
    expect(s.type(2, 2)).toBe(1);
    expect(s.style(2, 2)).toBe(5);
    s.clear(2, 2);
    expect(s.type(2, 2)).toBe(0);
    s.recomputeBounds();
    expect(s.maxRow).toBe(-1);
  });

  it('shifts rows and columns', () => {
    const s = new CellStore();
    for (let r = 0; r < 3000; r++) s.setValue(r, 0, T_NUM, r);
    s.shiftRows(10, 5);
    expect(s.payload(9, 0)).toBe(9);
    expect(s.type(10, 0)).toBe(0);
    expect(s.payload(15, 0)).toBe(10);
    expect(s.payload(3004, 0)).toBe(2999);
    s.shiftRows(10, -5);
    expect(s.payload(10, 0)).toBe(10);
    expect(s.payload(2999, 0)).toBe(2999);
    expect(s.type(3000, 0)).toBe(0);
    s.shiftCols(0, 2);
    expect(s.payload(5, 2)).toBe(5);
    s.shiftCols(0, -2);
    expect(s.payload(5, 0)).toBe(5);
  });
});

describe('StyleSheet', () => {
  it('interns and derives formats without duplicates', () => {
    const st = StyleSheet.createDefault();
    const a = st.derive(0, { font: { b: true } });
    const b = st.derive(0, { font: { b: true } });
    expect(a).toBe(b);
    expect(a).not.toBe(0);
    expect(st.fonts.items).toHaveLength(2);
    const c = st.derive(a, { numFmt: '0.00' });
    expect(st.resolve(c).numFmtId).toBe(2);
    expect(st.resolve(c).font.b).toBe(true);
    const d = st.derive(c, { numFmt: 'dd/mm/yyyy hh:mm' });
    expect(st.resolve(d).numFmtId).toBeGreaterThanOrEqual(164);
    expect(st.isDate(d)).toBe(true);
    expect(st.isDate(c)).toBe(false);
  });

  it('classifies date formats', () => {
    expect(isDateFormat('yyyy-mm-dd')).toBe(true);
    expect(isDateFormat('[h]:mm:ss')).toBe(true);
    expect(isDateFormat('"Day "0')).toBe(false);
    expect(isDateFormat('#,##0.00;[Red]-#,##0.00')).toBe(false);
    expect(isDateFormat('0.00E+00')).toBe(false);
    expect(isDateFormat('[$-409]mmm d, yyyy')).toBe(true);
  });
});

describe('colors', () => {
  it('resolves theme, indexed, rgb and tint', () => {
    const c = new ColorResolver();
    expect(c.css({ rgb: 'FF336699' })).toBe('#336699');
    expect(c.css({ indexed: 2 })).toBe('#FF0000');
    expect(c.css({ theme: 4 })).toBe('#4F81BD');
    expect(c.css({ auto: true }, '#000000')).toBe('#000000');
    expect(applyTint('000000', 0.5)).toBe('808080');
    expect(applyTint('FFFFFF', -0.5)).toBe('808080');
  });
});

describe('MergeIndex', () => {
  it('finds, rejects overlaps, expands selections', () => {
    const m = new MergeIndex();
    expect(m.add({ r1: 0, c1: 0, r2: 1, c2: 1 })).toBe(true);
    expect(m.add({ r1: 1, c1: 1, r2: 2, c2: 2 })).toBe(false);
    expect(m.add({ r1: 100, c1: 0, r2: 200, c2: 0 })).toBe(true);
    expect(m.find(150, 0)).toMatchObject({ r1: 100 });
    expect(m.find(150, 1)).toBeUndefined();
    expect(m.expand({ r1: 1, c1: 1, r2: 1, c2: 3 })).toEqual({ r1: 0, c1: 0, r2: 1, c2: 3 });
    m.removeIntersecting({ r1: 0, c1: 0, r2: 0, c2: 0 });
    expect(m.size).toBe(1);
  });
});

describe('Workbook / Sheet', () => {
  it('manages sheets and validates names', () => {
    const wb = createEmptyWorkbook();
    wb.addSheet('Data');
    expect(() => wb.addSheet('data')).toThrow();
    expect(sheetNameError('a/b')).not.toBeNull();
    expect(sheetNameError('x'.repeat(32))).not.toBeNull();
    wb.setDefinedName('Local', 'Data!$A$1', 1);
    wb.moveSheet(1, 0);
    expect(wb.sheetNames()).toEqual(['Data', 'Sheet1']);
    expect(wb.definedNames[0]!.localSheetId).toBe(0);
    wb.renameSheet(0, 'Data 2');
    expect(wb.getSheet('DATA 2')).toBeTruthy();
    wb.removeSheet(0);
    expect(wb.sheetNames()).toEqual(['Sheet1']);
    expect(wb.definedNames).toHaveLength(0);
    expect(() => wb.removeSheet(0)).toThrow();
  });

  it('stores values, formulas, rich text and computed results', () => {
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    s.setValue(0, 0, 3);
    s.setValue(0, 1, 'x');
    s.setValue(0, 2, false);
    s.setValue(0, 3, new FormulaError('#N/A'));
    s.setFormula(1, 0, '=A1*2');
    expect(s.getFormula(1, 0)).toBe('A1*2');
    expect(s.getValue(1, 0)).toBeNull();
    wb.setComputed({ sheet: 'Sheet1', row: 1, col: 0 }, 6);
    expect(s.getCell(1, 0)).toEqual({ v: 6, f: 'A1*2', s: 0, t: 'n' });
    s.setValue(1, 0, 'plain');
    expect(s.getFormula(1, 0)).toBeNull();
    s.setRichText(2, 0, [{ text: 'a', font: { b: true } }, { text: 'b' }]);
    expect(s.getValue(2, 0)).toBe('ab');
    expect(s.getRich(2, 0)).toHaveLength(2);
    expect((s.getValue(0, 3) as FormulaError).code).toBe('#N/A');
    expect(s.getValue(0, 2)).toBe(false);
    s.cols.set(4, { style: 7 });
    expect(s.getStyle(10, 4)).toBe(7);
    s.rows.set(10, { s: 9, customFormat: true });
    expect(s.getStyle(10, 4)).toBe(9);
    expect(s.usedRange()).toEqual({ r1: 0, c1: 0, r2: 2, c2: 3 });
  });

  it('insert/delete rows and cols move cells, merges, links, validations', () => {
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    s.setValue(5, 1, 'v');
    s.merges.add({ r1: 4, c1: 0, r2: 6, c2: 1 });
    s.hyperlinks.push({ ref: { r1: 5, c1: 1, r2: 5, c2: 1 }, location: 'A1' });
    s.dataValidations.push({ ranges: [{ r1: 0, c1: 1, r2: 9, c2: 1 }], type: 'whole' });
    s.comments.push({ row: 5, col: 1, author: 'a', text: 't' });
    s.autoFilter = { ref: 'A1:B10', inner: '' };
    s.rows.set(5, { ht: 30 });
    insertRows(s, 5, 2);
    expect(s.getValue(7, 1)).toBe('v');
    expect(s.merges.all[0]).toEqual({ r1: 4, c1: 0, r2: 8, c2: 1 });
    expect(s.hyperlinks[0]!.ref.r1).toBe(7);
    expect(s.comments[0]!.row).toBe(7);
    expect(s.rows.get(7)?.ht).toBe(30);
    expect(s.autoFilter.ref).toBe('A1:B12');
    deleteRows(s, 7, 1);
    expect(s.getValue(7, 1)).toBeNull();
    expect(s.hyperlinks).toHaveLength(0);
    insertCols(s, 0, 1);
    expect(s.dataValidations[0]!.ranges[0]).toMatchObject({ c1: 2, c2: 2 });
    deleteCols(s, 2, 1);
    expect(s.dataValidations).toHaveLength(0);
    expect(shiftSpan(2, 8, 4, -2, 100)).toEqual([2, 6]);
    expect(shiftSpan(4, 5, 4, -2, 100)).toBeNull();
  });
});
