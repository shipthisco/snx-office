import { describe, expect, it } from 'vitest';
import { fixture } from './testUtil';
import { createEmptyWorkbook } from '../model/workbook';
import { csvToSheet, detectDelimiter, importCsv, parseCsv, sheetToCsv } from './csv';
import { readXlsx } from './reader';

describe('csv', () => {
  it('parses quotes, doubled quotes, embedded newlines, CRLF and BOM', () => {
    expect(parseCsv('﻿a,"b,1","say ""hi"""\r\n"multi\nline",2,\n')).toEqual([
      ['a', 'b,1', 'say "hi"'],
      ['multi\nline', '2', ''],
    ]);
    expect(detectDelimiter('a;b;c\n1;2;3')).toBe(';');
    expect(detectDelimiter('a\tb')).toBe('\t');
  });

  it('imports typed values and exports them back', () => {
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    importCsv(s, 'name,qty,ok\n"Smith, J",1.5,TRUE\n,,\nx,-2e3,false');
    expect(s.getValue(1, 0)).toBe('Smith, J');
    expect(s.getValue(1, 1)).toBe(1.5);
    expect(s.getValue(1, 2)).toBe(true);
    expect(s.getValue(3, 1)).toBe(-2000);
    expect(sheetToCsv(s)).toBe('name,qty,ok\r\n"Smith, J",1.5,TRUE\r\n,,\r\nx,-2000,FALSE\r\n');
    const t = csvToSheet(wb, 'a\tb\n1\t2', 'Imported');
    expect(t.getValue(1, 1)).toBe(2);
    expect(sheetToCsv(t, { delimiter: ';', eol: '\n' })).toBe('a;b\n1;2\n');
  });

  it('exports a fixture sheet with gaps and a custom formatter', () => {
    const wb = readXlsx(fixture('shipments.xlsx'));
    const csv = sheetToCsv(wb.getSheet('Rates')!, { format: (v) => (v === null ? '' : String(v)) });
    const lines = csv.split('\r\n');
    expect(lines[0]).toBe('Lane,Q1,Q2,Q3,Q4,Total');
    expect(lines[1]).toBe('DXB-RTM,102,112,122,132,');
    expect(lines[5]).toBe(',,,,,');
    expect(lines[6]).toBe('Cross-sheet,,,,,');
  });
});
