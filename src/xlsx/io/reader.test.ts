import { describe, expect, it } from 'vitest';
import { fixture } from './testUtil';
import { readXlsx } from './reader';
import { FormulaError } from '../../formula/types';


describe('readXlsx(shipments.xlsx)', () => {
  const wb = readXlsx(fixture('shipments.xlsx'));

  it('reads both sheets in order, active sheet first', () => {
    expect(wb.sheetNames()).toEqual(['Shipments', 'Rates']);
    expect(wb.sheets[0]!.loaded).toBe(true);
    expect(wb.sheets[1]!.loaded).toBe(false); // lazy
    expect(wb.getSheet('rates')!.loaded).toBe(true);
  });

  it('reads values of every type', () => {
    const s = wb.getSheet('Shipments')!;
    expect(s.getValue(0, 0)).toBe('Ref');
    expect(s.getValue(1, 0)).toBe('SHP-1002');
    expect(s.getValue(1, 3)).toBe(46084);
    expect(s.getValue(2, 5)).toBe(2.25);
    expect(s.getValue(200, 0)).toBe('SHP-1201');
    expect(s.getValue(500, 0)).toBeNull();
    expect(s.getType(0, 0)).toBe('s');
    expect(s.getType(1, 3)).toBe('n');
  });

  it('reads formulas (cached value empty -> blank)', () => {
    const s = wb.getSheet(0)!;
    expect(s.getFormula(0, 10)).toBe('SUM(G2:G201)');
    expect(s.getFormula(1, 6)).toBe('E2*F2');
    expect(s.getFormula(5, 10)).toBe('IF(K1>100000,"High","Low")');
    expect(s.getValue(0, 10)).toBeNull();
    expect(s.getType(0, 10)).toBe('blank');
    expect(wb.getFormula({ sheet: 'Rates', row: 6, col: 1 })).toBe('Shipments!K1/1000');
    let n = 0;
    wb.forEachFormula(() => n++);
    expect(n).toBeGreaterThan(200);
  });

  it('resolves styles: header fill/font, number formats, borders, alignment', () => {
    const s = wb.getSheet(0)!;
    const head = wb.styles.resolve(s.getStyle(0, 0));
    expect(head.font.b).toBe(true);
    expect(wb.styles.colors.css(head.font.color)).toBe('#FFFFFF');
    expect(head.fill.patternType).toBe('solid');
    expect(wb.styles.colors.css(head.fill.fg)).toBe('#1F4E79');
    expect(head.alignment.horizontal).toBe('center');
    expect(head.font.sz).toBe(11); // inherited from font 0
    const date = wb.styles.resolve(s.getStyle(1, 3));
    expect(date.numFmt).toBe('yyyy-mm-dd');
    expect(wb.styles.isDate(s.getStyle(1, 3))).toBe(true);
    expect(wb.styles.resolve(s.getStyle(1, 5)).numFmt).toBe('0.00');
    expect(wb.styles.resolve(s.getStyle(1, 6)).numFmt).toBe('#,##0.00');
    const total = wb.styles.resolve(s.getStyle(0, 10));
    expect(total.border.left?.style).toBe('thin');
    expect(wb.styles.colors.css(total.border.left?.color)).toBe('#999999');
    expect(wb.styles.colors.css({ theme: 1 })).toBe('#000000');
  });

  it('reads merges, freeze, autofilter, column widths, drawings, defined names', () => {
    const s = wb.getSheet(0)!;
    expect(s.merges.all).toEqual([{ r1: 7, c1: 9, r2: 8, c2: 10 }]);
    expect(s.merges.find(8, 10)).toBeTruthy();
    expect(s.view.frozenRows).toBe(1);
    expect(s.view.frozenCols).toBe(1);
    expect(s.autoFilter?.ref).toBe('A1:H201');
    expect(s.cols.get(0)?.width).toBe(12);
    expect(s.cols.get(9)?.width).toBe(18);
    expect(s.cols.get(1)).toBeUndefined();
    expect(s.drawings).toEqual([{ rId: 'rId1', path: 'xl/drawings/drawing1.xml' }]);
    expect(wb.definedNames[0]).toMatchObject({ name: '_xlnm._FilterDatabase', localSheetId: 0, hidden: true });
    expect(wb.fullCalcOnLoad).toBe(true);
  });

  it('implements FormulaHost', () => {
    expect(wb.getValue({ sheet: 'Rates', row: 1, col: 1 })).toBe(102);
    wb.setComputed({ sheet: 'Rates', row: 1, col: 5 }, 468);
    expect(wb.getValue({ sheet: 'Rates', row: 1, col: 5 })).toBe(468);
    expect(wb.getFormula({ sheet: 'Rates', row: 1, col: 5 })).toBe('SUM(B2:E2)');
    expect(wb.getUsedRange('Rates')).toEqual({ rows: 9, cols: 6 });
    const vals: number[] = [];
    wb.forEachValueInRange('Rates', { r1: 1, c1: 1, r2: 4, c2: 1 }, (_r, _c, v) => vals.push(v as number));
    expect(vals).toEqual([102, 103, 104, 105]);
  });
});

describe('readXlsx edge cases', () => {
  it('handles implicit positions, shared formulas, rich/inline strings, errors, booleans, t="d"', async () => {
    const { OpcPackage } = await import('../../core/zip');
    const pkg = new OpcPackage();
    pkg.setText('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
    pkg.setText('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    pkg.setText('xl/workbook.xml', '<x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><x:workbookPr date1904="1"/><x:sheets><x:sheet name="S" sheetId="1" r:id="rId1"/></x:sheets><x:definedNames><x:definedName name="Rate">S!$B$1</x:definedName></x:definedNames></x:workbook>');
    pkg.setText('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>');
    pkg.setText('xl/sharedStrings.xml', '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>plain &amp; simple</t></si><si><r><rPr><b/><sz val="12"/></rPr><t>Bold</t></r><r><t xml:space="preserve"> tail</t></r><rPh sb="0" eb="1"><t>ignored</t></rPh></si><si><t>a_x000D_b</t></si></sst>');
    pkg.setText(
      'xl/worksheets/sheet1.xml',
      '<x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:sheetData>' +
        '<x:row><x:c t="s"><x:v>0</x:v></x:c><x:c><x:v>5</x:v></x:c><x:c t="s"><x:v>1</x:v></x:c></x:row>' +
        '<x:row r="3"><x:c r="A3"><x:v>1</x:v></x:c><x:c r="B3"><x:f t="shared" ref="B3:B5" si="0">A3*$B$1+SUM(A$1:A3)</x:f><x:v>7</x:v></x:c></x:row>' +
        '<x:row r="4"><x:c r="A4"><x:v>2</x:v></x:c><x:c r="B4"><x:f t="shared" si="0"/><x:v>9</x:v></x:c></x:row>' +
        '<x:row r="5"><x:c r="B5"><x:f t="shared" si="0"/></x:c><x:c r="C5" t="e"><x:v>#DIV/0!</x:v></x:c><x:c r="D5" t="b"><x:v>1</x:v></x:c><x:c r="E5" t="d"><x:v>2024-01-15T12:00:00</x:v></x:c></x:row>' +
        '<x:row r="6" ht="30" customHeight="1" hidden="1"><x:c r="A6" t="inlineStr"><x:is><x:r><x:t>in</x:t></x:r><x:r><x:rPr><x:i/></x:rPr><x:t>line</x:t></x:r></x:is></x:c><x:c r="B6" t="str"><x:f>_xlfn.CONCAT("a","b")</x:f><x:v>ab</x:v></x:c><x:c r="C6" t="s"><x:v>2</x:v></x:c></x:row>' +
        '</x:sheetData></x:worksheet>'
    );
    const wb = readXlsx(pkg.write());
    const s = wb.getSheet(0)!;
    expect(wb.date1904).toBe(true);
    expect(wb.getDefinedName('rate')).toBe('S!$B$1');
    expect(s.getValue(0, 0)).toBe('plain & simple');
    expect(s.getValue(0, 1)).toBe(5);
    expect(s.getValue(0, 2)).toBe('Bold tail');
    expect(s.getRich(0, 2)?.[0]).toMatchObject({ text: 'Bold', font: { b: true, sz: 12 } });
    expect(s.getFormula(2, 1)).toBe('A3*$B$1+SUM(A$1:A3)');
    expect(s.getFormula(3, 1)).toBe('A4*$B$1+SUM(A$1:A4)');
    expect(s.getFormula(4, 1)).toBe('A5*$B$1+SUM(A$1:A5)');
    expect(s.getValue(3, 1)).toBe(9);
    expect((s.getValue(4, 2) as FormulaError).code).toBe('#DIV/0!');
    expect(s.getValue(4, 3)).toBe(true);
    expect(s.getValue(4, 4)).toBe(45306.5);
    expect(s.getValue(5, 0)).toBe('inline');
    expect(s.getRich(5, 0)?.[1]?.font?.i).toBe(true);
    expect(s.getFormula(5, 1)).toBe('CONCAT("a","b")');
    expect(s.getValue(5, 1)).toBe('ab');
    expect(s.getValue(5, 2)).toBe('a\rb');
    expect(s.rows.get(5)).toEqual({ ht: 30, customHeight: true, hidden: true });
  });
});
