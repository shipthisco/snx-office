import { describe, expect, it } from 'vitest';
import { makeEnv } from './testUtil';
import { StructureOps } from './structure';

describe('structure: defined names', () => {
  it('names follow inserted rows, become #REF! on delete, and formulas recalc; undo restores', () => {
    const e = makeEnv();
    const st = new StructureOps(e.ctx, e.ops, () => undefined);
    e.ops.setEntry(1, 0, '2'); // A2
    e.wb.setDefinedName('Rate', 'Sheet1!$A$2');
    e.ops.setEntry(4, 2, '=Rate*100'); // C5
    expect(e.sheet.getValue(4, 2)).toBe(200);
    st.insert('row', 0, 2);
    expect(e.wb.definedNames[0]!.ref).toBe('Sheet1!$A$4');
    expect(e.sheet.getValue(6, 2)).toBe(200);
    e.ops.setEntry(3, 0, '5'); // the name's new cell drives the formula
    expect(e.sheet.getValue(6, 2)).toBe(500);
    st.remove('row', 3, 1);
    expect(e.wb.definedNames[0]!.ref).toBe('Sheet1!#REF!');
    expect(String(e.sheet.getValue(5, 2))).toBe('#REF!');
    e.undo.undo();
    expect(e.wb.definedNames[0]!.ref).toBe('Sheet1!$A$4');
    expect(e.sheet.getValue(6, 2)).toBe(500);
    e.undo.undo(); // the edit of A4
    e.undo.undo(); // the insert
    expect(e.wb.definedNames[0]!.ref).toBe('Sheet1!$A$2');
    expect(e.sheet.getValue(4, 2)).toBe(200);
  });
});

describe('structure: drawings follow their cells', () => {
  it('chart anchor and series refs move on insert, saved file has new anchors; undo restores', async () => {
    const { fixture } = await import('../io/testUtil');
    const { readXlsx, writeXlsx } = await import('../io');
    const { OpcPackage } = await import('../../core/zip');
    const { shiftAnchorsXml } = await import('../drawing/shift');
    const wb = readXlsx(fixture('shipments.xlsx'));
    const e = makeEnv(wb);
    const sheet = wb.sheets.find((s) => s.drawings.length)!;
    e.view.setSheet(sheet);
    const st = new StructureOps(e.ctx, e.ops, () => undefined);
    st.insert('row', 0, 2);
    st.insert('col', 0, 1);
    const pkg = OpcPackage.read(writeXlsx(wb));
    const d = pkg.text('xl/drawings/drawing1.xml')!;
    expect(d).toContain('<from><col>13</col><colOff>0</colOff><row>3</row>');
    expect(pkg.text('xl/charts/chart1.xml')).toContain('<f>Shipments!$F$4:$F$13</f>');
    e.undo.undo();
    e.undo.undo();
    expect(wb.pkg!.text('xl/drawings/drawing1.xml')).toContain('<from><col>12</col><colOff>0</colOff><row>1</row>');
    expect(wb.pkg!.text('xl/charts/chart1.xml')).toContain("<f>'Shipments'!$E$2:$E$11</f>");
    // deleting the anchor row collapses the anchor onto the deletion point
    const x = '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>99</xdr:rowOff></xdr:from>';
    expect(shiftAnchorsXml(x, 'row', 3, -3)).toBe('<xdr:from><xdr:col>1</xdr:col><xdr:colOff>5</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>');
    expect(shiftAnchorsXml(x, 'row', 10, 3)).toBeNull();
  });
});

describe('structure: merges', () => {
  it('deleting one column inside a merge shrinks it (B2:E6 -> B2:D6); deleting all its columns removes it', () => {
    const e = makeEnv();
    const st = new StructureOps(e.ctx, e.ops, () => undefined);
    e.sheet.merges.add({ r1: 1, c1: 1, r2: 5, c2: 4 });
    st.remove('col', 2, 1);
    expect(e.sheet.merges.all).toEqual([{ r1: 1, c1: 1, r2: 5, c2: 3 }]);
    st.remove('col', 1, 1);
    expect(e.sheet.merges.all).toEqual([{ r1: 1, c1: 1, r2: 5, c2: 2 }]);
    st.remove('col', 1, 2);
    expect(e.sheet.merges.all).toEqual([]);
  });
});
