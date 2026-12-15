import { describe, expect, it } from 'vitest';
import { fixture, dump } from './testUtil';
import { readXlsx } from './reader';
import { writeXlsx } from './writer';
import { createEmptyWorkbook, type Workbook } from '../model/workbook';
import type { Sheet } from '../model/sheet';
import { OpcPackage } from '../../core/zip';
import { insertCols, insertRows } from '../model/structure';


/** Everything observable about a sheet, for equality checks. */
function snapshot(s: Sheet): unknown {
  const cells: unknown[] = [];
  s.forEachCell((r, c) => cells.push([r, c, s.getCell(r, c)]));
  const rows: unknown[] = [];
  s.rows.forEach((p, i) => rows.push([i, p]));
  const cols: unknown[] = [];
  s.cols.forEach((p, i) => cols.push([i, p]));
  return {
    name: s.name, cells, rows, cols, merges: s.merges.all, view: { ...s.view, extraAttrs: undefined },
    autoFilter: s.autoFilter, cf: s.conditionalFormats.map((c) => ({ ...c, rules: c.rules.map((r) => ({ ...r, raw: undefined })) })),
    dv: s.dataValidations.map((d) => ({ ...d, raw: undefined })), links: s.hyperlinks.map((h) => ({ ...h, rId: undefined })),
    drawings: s.drawings, defaultRowHeight: s.defaultRowHeight, defaultColWidth: s.defaultColWidth,
  };
}

function wbSnapshot(wb: Workbook): unknown {
  wb.loadAll();
  return {
    sheets: wb.sheets.map(snapshot),
    names: wb.definedNames,
    styles: wb.sheets.map((s) => {
      const out: unknown[] = [];
      s.forEachCell((r, c) => out.push(wb.styles.resolve(s.getStyle(r, c))));
      return out;
    }),
  };
}

describe('writeXlsx round-trip', () => {
  it('shipments.xlsx: read -> write -> read is equal (unedited, verbatim path)', () => {
    const a = readXlsx(fixture('shipments.xlsx'));
    const bytes = writeXlsx(a);
    const b = readXlsx(bytes);
    expect(wbSnapshot(b)).toEqual(wbSnapshot(readXlsx(fixture('shipments.xlsx'))));
  });

  it('shipments.xlsx: forced rewrite of every part is equal and keeps foreign parts', () => {
    const a = readXlsx(fixture('shipments.xlsx'), { lazy: false });
    for (const s of a.sheets) s.dirty = true;
    a.styles.dirty = true;
    const bytes = writeXlsx(a);
    dump('shipments-roundtrip.xlsx', bytes);
    const b = readXlsx(bytes);
    expect(wbSnapshot(b)).toEqual(wbSnapshot(readXlsx(fixture('shipments.xlsx'))));
    const pkg = OpcPackage.read(bytes);
    for (const p of ['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/theme/theme1.xml', 'xl/worksheets/_rels/sheet1.xml.rels', 'docProps/core.xml']) {
      expect(pkg.has(p), p).toBe(true);
    }
    const sheetXml = pkg.text('xl/worksheets/sheet1.xml')!;
    expect(sheetXml).toMatch(/<drawing [^>]*r:id="rId1"\/>/);
    expect(sheetXml.indexOf('<mergeCells')).toBeLessThan(sheetXml.indexOf('<pageMargins'));
    expect(sheetXml.indexOf('<autoFilter')).toBeLessThan(sheetXml.indexOf('<mergeCells'));
    expect(pkg.text('[Content_Types].xml')).toContain('sharedStrings');
  });

  it('edits survive: values, formulas, styles, merges, rows, new sheet, rename, delete', () => {
    const a = readXlsx(fixture('shipments.xlsx'));
    const s = a.getSheet(0)!;
    s.setValue(1, 0, 'EDITED');
    s.setValue(300, 2, 42.5);
    s.setFormula(301, 2, 'SUM(C1:C300)', 42.5);
    const bold = a.styles.derive(s.getStyle(1, 0), { font: { b: true, color: { rgb: 'FFFF0000' } }, fill: { patternType: 'solid', fg: { rgb: 'FFFFFF00' } } });
    s.setStyle(1, 0, bold);
    const pct = a.styles.derive(0, { numFmt: '0.0%' });
    s.setValue(302, 0, 0.125);
    s.setStyle(302, 0, pct);
    s.merges.add({ r1: 305, c1: 0, r2: 306, c2: 2 });
    s.rows.set(310, { ht: 40, customHeight: true });
    s.view.frozenRows = 2;
    const n = a.addSheet('New One');
    n.setValue(0, 0, 'hello');
    n.setValue(1, 0, true);
    a.renameSheet(1, 'Rates 2026');
    const rates = a.getSheet(1)!;
    expect(rates.name).toBe('Rates 2026');
    const bytes = writeXlsx(a);
    dump('shipments-edited.xlsx', bytes);

    const b = readXlsx(bytes, { lazy: false });
    expect(b.sheetNames()).toEqual(['Shipments', 'Rates 2026', 'New One']);
    const t = b.getSheet(0)!;
    expect(t.getValue(1, 0)).toBe('EDITED');
    expect(t.getValue(300, 2)).toBe(42.5);
    expect(t.getFormula(301, 2)).toBe('SUM(C1:C300)');
    expect(t.getValue(301, 2)).toBe(42.5);
    const st = b.styles.resolve(t.getStyle(1, 0));
    expect(st.font.b).toBe(true);
    expect(st.font.color?.rgb).toBe('FFFF0000');
    expect(st.fill.fg?.rgb).toBe('FFFFFF00');
    expect(b.styles.resolve(t.getStyle(302, 0)).numFmt).toBe('0.0%');
    expect(t.merges.find(306, 2)).toEqual({ r1: 305, c1: 0, r2: 306, c2: 2 });
    expect(t.rows.get(310)).toEqual({ ht: 40, customHeight: true });
    expect(t.view.frozenRows).toBe(2);
    expect(b.getSheet('New One')!.getValue(1, 0)).toBe(true);
    expect(b.getSheet('Rates 2026')!.getFormula(1, 5)).toBe('SUM(B2:E2)');

    // delete a sheet
    b.removeSheet(2);
    const c = readXlsx(writeXlsx(b));
    expect(c.sheetNames()).toEqual(['Shipments', 'Rates 2026']);
    expect(OpcPackage.read(writeXlsx(c)).paths().filter((p) => p.startsWith('xl/worksheets/sheet')).length).toBe(2);
  });

  it('keeps shared formulas shared, and expands them after structural edits', () => {
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    for (let r = 0; r < 5; r++) s.setValue(r, 0, r + 1);
    s.sharedGroups.push({ row: 0, col: 1, text: 'A1*2', ref: { r1: 0, c1: 1, r2: 4, c2: 1 } });
    s.formulas.push({ text: 'A1*2', group: 0 });
    s.cells.setFormulaId(0, 1, s.formulas.length);
    for (let r = 1; r < 5; r++) s.cells.setFormulaId(r, 1, -1);
    s.touch();
    let bytes = writeXlsx(wb);
    let xml = OpcPackage.read(bytes).text('xl/worksheets/sheet1.xml')!;
    expect(xml).toContain('<f t="shared" ref="B1:B5" si="0">A1*2</f>');
    expect(xml).toContain('<f t="shared" si="0"/>');
    expect(readXlsx(bytes).getSheet(0)!.getFormula(4, 1)).toBe('A5*2');

    insertRows(s, 2, 1);
    expect(s.getFormula(5, 1)).toBe('A5*2'); // text is rewritten by the formula engine, not the model
    bytes = writeXlsx(wb);
    xml = OpcPackage.read(bytes).text('xl/worksheets/sheet1.xml')!;
    expect(xml).not.toContain('t="shared"');
    expect(readXlsx(bytes).getSheet(0)!.getValue(5, 0)).toBe(5);
  });

  it('adds _xlfn. prefixes on save and strips them on read', () => {
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    s.setFormula(0, 0, 'XLOOKUP(1,B:B,C:C)&CONCAT("SUM(",TEXTJOIN(",",TRUE,D1:D2))');
    const bytes = writeXlsx(wb);
    const xml = OpcPackage.read(bytes).text('xl/worksheets/sheet1.xml')!;
    expect(xml).toContain('_xlfn.XLOOKUP(1,B:B,C:C)&amp;_xlfn.CONCAT("SUM(",_xlfn.TEXTJOIN(');
    expect(readXlsx(bytes).getSheet(0)!.getFormula(0, 0)).toBe('XLOOKUP(1,B:B,C:C)&CONCAT("SUM(",TEXTJOIN(",",TRUE,D1:D2))');
  });

  it('hyperlinks, data validation, conditional formatting and comments round-trip', () => {
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    s.setValue(0, 0, 'link');
    s.hyperlinks.push({ ref: { r1: 0, c1: 0, r2: 0, c2: 0 }, target: 'https://example.com/?a=1&b=2', tooltip: 'Go' });
    s.hyperlinks.push({ ref: { r1: 1, c1: 0, r2: 1, c2: 0 }, location: 'Sheet1!C3', display: 'C3' });
    s.dataValidations.push({ ranges: [{ r1: 0, c1: 3, r2: 9, c2: 3 }], type: 'list', formula1: '"Yes,No"', allowBlank: true });
    const dxf = wb.styles.addDxf({ fill: { patternType: 'solid', fg: { rgb: 'FFFFC7CE' } } });
    s.conditionalFormats.push({
      ranges: [{ r1: 0, c1: 4, r2: 9, c2: 4 }],
      rules: [
        { type: 'cellIs', operator: 'greaterThan', priority: 1, dxfId: dxf, formulas: ['5'] },
        { type: 'colorScale', priority: 2, formulas: [], colorScale: { cfvo: [{ type: 'min' }, { type: 'max' }], colors: [{ rgb: 'FFF8696B' }, { rgb: 'FF63BE7B' }] } },
      ],
    });
    const bytes = writeXlsx(wb);
    dump('features.xlsx', bytes);
    const t = readXlsx(bytes).getSheet(0)!;
    expect(t.hyperlinks[0]).toMatchObject({ target: 'https://example.com/?a=1&b=2', tooltip: 'Go' });
    expect(t.hyperlinks[1]).toMatchObject({ location: 'Sheet1!C3', display: 'C3' });
    expect(t.dataValidations[0]).toMatchObject({ type: 'list', formula1: '"Yes,No"', ranges: [{ r1: 0, c1: 3, r2: 9, c2: 3 }] });
    expect(t.conditionalFormats[0]!.rules[0]).toMatchObject({ type: 'cellIs', operator: 'greaterThan', dxfId: dxf, formulas: ['5'] });
    expect(t.conditionalFormats[0]!.rules[1]!.colorScale!.colors[1]).toEqual({ rgb: 'FF63BE7B' });
  });
});

describe('sheet tab state', () => {
  it('writes tab colour and keeps exactly one selected tab', () => {
    const wb = createEmptyWorkbook();
    wb.addSheet('Two');
    wb.getSheet(0)!.view.extraAttrs['tabSelected'] = '1';
    wb.getSheet(1)!.tabColor = { rgb: 'FF00B050' };
    wb.activeSheet = 1;
    const pkg = OpcPackage.read(writeXlsx(wb));
    expect(pkg.text('xl/worksheets/sheet1.xml')).not.toContain('tabSelected');
    expect(pkg.text('xl/worksheets/sheet2.xml')).toContain('tabSelected="1"');
    expect(pkg.text('xl/worksheets/sheet2.xml')).toContain('<sheetPr><tabColor rgb="FF00B050"/></sheetPr>');
    expect(pkg.text('xl/workbook.xml')).toContain('activeTab="1"');
    // verbatim (clean) sheet that loses the selection gets patched in place
    const again = readXlsx(writeXlsx(wb));
    again.activeSheet = 0;
    const p2 = OpcPackage.read(writeXlsx(again));
    expect(p2.text('xl/worksheets/sheet2.xml')).toContain('tabSelected="0"');
    expect(readXlsx(p2.write()).getSheet(1)!.tabColor).toEqual({ rgb: 'FF00B050' });
  });
});

describe('createEmptyWorkbook', () => {
  it('writes a valid minimal package that reads back', () => {
    const wb = createEmptyWorkbook();
    wb.getSheet(0)!.setValue(0, 0, 'x');
    const bytes = writeXlsx(wb);
    dump('new.xlsx', bytes);
    const pkg = OpcPackage.read(bytes);
    expect(pkg.paths().sort()).toEqual(
      ['[Content_Types].xml', '_rels/.rels', 'docProps/app.xml', 'docProps/core.xml', 'xl/_rels/workbook.xml.rels', 'xl/sharedStrings.xml', 'xl/styles.xml', 'xl/workbook.xml', 'xl/worksheets/sheet1.xml'].sort()
    );
    for (const p of pkg.paths()) expect(() => new DOMParser().parseFromString(pkg.text(p)!, 'application/xml').documentElement.tagName, p).not.toThrow();
    for (const p of pkg.paths()) {
      const doc = new DOMParser().parseFromString(pkg.text(p)!, 'application/xml');
      expect(doc.getElementsByTagName('parsererror').length, p).toBe(0);
    }
    const back = readXlsx(bytes);
    expect(back.sheetNames()).toEqual(['Sheet1']);
    expect(back.getSheet(0)!.getValue(0, 0)).toBe('x');
  });

  it('never writes the internal #CIRC! error (stores 0 like Excel)', async () => {
    const { FormulaError } = await import('../../formula/types');
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    s.setFormula(0, 0, 'A1+1', new FormulaError('#CIRC!'));
    s.setFormula(1, 0, '1/0', new FormulaError('#DIV/0!'));
    const xml = OpcPackage.read(writeXlsx(wb)).text('xl/worksheets/sheet1.xml')!;
    expect(xml).not.toContain('#CIRC!');
    expect(xml).toContain('<c r="A1"><f>A1+1</f><v>0</v></c>');
    expect(xml).toContain('t="e"><f>1/0</f><v>#DIV/0!</v>');
  });

  it('comments moved by an insert/delete are written at their new cells (part and VML regenerated)', () => {
    const wb = createEmptyWorkbook();
    const s = wb.getSheet(0)!;
    s.setValue(1, 4, 'x');
    s.comments.push({ row: 1, col: 4, author: 'A', text: 'note' });
    s.commentsEdited = true;
    const once = readXlsx(writeXlsx(wb));
    const s1 = once.getSheet(0)!;
    expect(s1.comments[0]).toMatchObject({ row: 1, col: 4 });
    insertCols(s1, 0, 1);
    const bytes = writeXlsx(once);
    const pkg = OpcPackage.read(bytes);
    const part = pkg.paths().find((p) => /comments\d*\.xml$/.test(p))!;
    expect(pkg.text(part)).toContain('ref="F2"');
    const vml = pkg.paths().find((p) => p.endsWith('.vml'));
    if (vml) expect(pkg.text(vml)).toContain('<x:Column>5</x:Column>');
    expect(readXlsx(bytes).getSheet(0)!.comments[0]).toMatchObject({ row: 1, col: 5 });
  });
});
