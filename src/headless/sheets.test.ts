// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { fixture } from '../xlsx/io/testUtil';
import { readSheetArrays, readSheetNames, readSheetRows, writeWorkbook, objectsToRows, readCsvArrays } from './sheets';

const shipments = fixture('shipments.xlsx');

describe('headless sheets (no DOM)', () => {
  it('lists sheet names', () => {
    expect(readSheetNames(shipments)).toEqual(['Shipments', 'Rates']);
  });

  it('reads rows as header-keyed objects with displayed text', () => {
    const rows = readSheetRows(shipments);
    expect(rows.length).toBe(200);
    expect(rows[0]['Ref']).toBe('SHP-1002');
    expect(rows[0]['Date']).toMatch(/^2026-\d\d-\d\d$/); // date number format applied
    expect(typeof rows[0]['Weight (kg)']).toBe('string');
    expect(rows[0]['Status']).toBe('Delivered');
    expect(rows[1]['Status']).toBe('In transit');
  });

  it('reads raw values and a sheet by name', () => {
    const rates = readSheetArrays(shipments, { sheet: 'Rates', raw: true });
    expect(rates[0]).toEqual(['Lane', 'Q1', 'Q2', 'Q3', 'Q4', 'Total']);
    expect(rates[1][1]).toBe(102);
  });

  it('dedupes and names empty headers like Excel tables', () => {
    const bytes = writeWorkbook([{ name: 'S', rows: [['A', 'A', null, 'B'], [1, 2, 3, 4], [], [5, 6, 7, 8]] }]);
    const rows = readSheetRows(bytes, { raw: true });
    expect(Object.keys(rows[0])).toEqual(['A', 'A_1', '__EMPTY', 'B']);
    expect(rows.length).toBe(2); // blank row dropped
    expect(readSheetRows(bytes, { raw: true, blankrows: true }).length).toBe(3);
  });

  it('writes a workbook that reads back, with dates, bold header and sheet name', () => {
    const bytes = writeWorkbook([{ name: 'Reconciliation', rows: objectsToRows([{ GSTIN: '29ABC', Amount: 1500.5, Date: new Date(2026, 0, 31) }]), boldHeader: true, colWidths: [20] }]);
    expect(readSheetNames(bytes)).toEqual(['Reconciliation']);
    expect(readSheetRows(bytes)).toEqual([{ GSTIN: '29ABC', Amount: '1500.5', Date: '2026-01-31' }]);
  });

  it('parses CSV', () => {
    expect(readCsvArrays('a,b\n"x,1",2\n')).toEqual([['a', 'b'], ['x,1', '2']]);
  });

  it('finds data that does not start at A1', () => {
    const bytes = writeWorkbook([{ name: 'S', rows: [[], [null, 'Ref', 'Qty'], [null, 'A1', 3]] }]);
    expect(readSheetRows(bytes, { raw: true })).toEqual([{ Ref: 'A1', Qty: 3 }]);
  });

  it('applies number-format overrides by built-in id only', () => {
    const rows = (fmt: string) => writeWorkbook([{ name: 'S', rows: [['When'], [new Date(2024, 2, 9)]] }], { dateFormat: fmt });
    const shortDate = rows('m/d/yyyy'); // Excel's built-in id 14
    expect(readSheetRows(shortDate)[0]['When']).toBe('3/9/2024');
    expect(readSheetRows(shortDate, { numFmtOverrides: { 14: 'm/d/yy' } })[0]['When']).toBe('3/9/24');
    const custom = rows('yyyy-mm-dd');
    expect(readSheetRows(custom, { numFmtOverrides: { 14: 'm/d/yy' } })[0]['When']).toBe('2024-03-09');
  });

  it('keeps header keys unique when a header looks like a generated duplicate', () => {
    const bytes = writeWorkbook([{ name: 'S', rows: [['Name', 'Name', 'Name_1'], [1, 2, 3]] }]);
    expect(readSheetRows(bytes, { raw: true })).toEqual([{ Name: 1, Name_1: 2, Name_1_1: 3 }]);
  });
});
