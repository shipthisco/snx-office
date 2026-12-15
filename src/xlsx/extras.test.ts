import { beforeAll, describe, expect, it } from 'vitest';
import { OpcPackage } from '../core/zip';
import { stubCanvas } from './edit/testUtil';
import { fixture } from './io/testUtil';
import { readXlsx } from './io';
import { XlsxEditor } from './view/editor';
import { readChart, readDrawing } from './drawing/reader';
import { chartData, resolveRef } from './drawing/chartPaint';
import { listItems, listValidationAt } from './notes/validation';
import { setComment } from './notes/comments';
import { createEmptyWorkbook } from './model';

beforeAll(() => {
  stubCanvas();
  const g = globalThis as unknown as Record<string, unknown>;
  g['requestAnimationFrame'] ??= (fn: (t: number) => void) => setTimeout(() => fn(performance.now()), 0) as unknown as number;
  g['cancelAnimationFrame'] ??= (id: number) => clearTimeout(id);
});

async function open(bytes: Uint8Array, mode: 'edit' | 'view' = 'edit'): Promise<XlsxEditor> {
  const host = document.createElement('div');
  document.body.append(host);
  const ed = new XlsxEditor(host, { mode, author: 'Tester' });
  await ed.load(bytes);
  return ed;
}

describe('formula engine wired through the editor (shipments.xlsx)', () => {
  it('computes on load, recalculates dependents after an edit, cross-sheet too', async () => {
    const ed = await open(fixture('shipments.xlsx'));
    const calc = ed.editing.calc;
    calc.build();
    const ship = ed.wb.getSheet('Shipments')!;
    const rates = ed.wb.getSheet('Rates')!;
    const k1 = ship.getValue(0, 10) as number;
    expect(typeof k1).toBe('number');
    expect(ship.getValue(1, 6)).toBe(574 * 2);
    expect(rates.getValue(6, 1)).toBeCloseTo(k1 / 1000);
    expect(rates.getValue(8, 1)).toBe(3141.59);
    // Edit E2 (weight): G2 = E2*F2 and K1 = SUM(G2:G201) and Rates!B7 follow.
    ed.showSheet(0);
    ed.editing.ops.setEntry(1, 4, '1000');
    expect(ship.getValue(1, 6)).toBe(2000);
    expect(ship.getValue(0, 10)).toBeCloseTo(k1 + (1000 - 574) * 2);
    expect(rates.getValue(6, 1)).toBeCloseTo((k1 + 852) / 1000);
    ed.undo();
    expect(ship.getValue(0, 10)).toBeCloseTo(k1);
    ed.destroy();
  });

  it('insert row shifts formula references and keeps totals', async () => {
    const ed = await open(fixture('shipments.xlsx'));
    ed.editing.calc.build();
    const ship = ed.wb.getSheet('Shipments')!;
    const k1 = ship.getValue(0, 10);
    ed.view.setSelection({ ranges: [{ r1: 4, c1: 0, r2: 4, c2: 16383 }], active: { row: 4, col: 0 }, anchor: { row: 4, col: 0 } });
    ed.editing.commands.insert('rowAbove');
    expect(ship.getFormula(0, 10)).toBe('SUM(G2:G202)');
    expect(ship.getFormula(5, 6)).toBe('E6*F6');
    expect(ship.getValue(0, 10)).toBe(k1);
    expect(ed.wb.getSheet('Rates')!.getFormula(6, 1)).toBe('Shipments!K1/1000');
    ed.destroy();
  });

  it('view mode refuses edits and hides editing toolbar groups via snx-edit-only', async () => {
    const ed = await open(fixture('shipments.xlsx'), 'view');
    expect(ed.editing.ops.setEntry(1, 4, '5')).toBe(false);
    expect(ed.toolbar.get('condFormat')?.classList.contains('snx-edit-only')).toBe(true);
    expect(ed.host.dataset['mode']).toBe('view');
    ed.destroy();
  });

  it('exports the active sheet as CSV with displayed values', async () => {
    const ed = await open(fixture('shipments.xlsx'));
    ed.editing.calc.build();
    const csv = (await ed.export('csv')) as string;
    const lines = csv.split(/\r?\n/);
    expect(lines[0]!.startsWith('Ref,Origin,Destination,Date')).toBe(true);
    expect(lines[1]).toContain('SHP-1002');
    ed.destroy();
  });
});

describe('drawings and charts', () => {
  it('reads the chart anchor and series of shipments.xlsx and resolves live values', () => {
    const wb = readXlsx(fixture('shipments.xlsx'));
    const sheet = wb.getSheet(0)!;
    expect(sheet.drawings).toHaveLength(1);
    const objs = readDrawing(wb.pkg!, sheet.drawings[0]!.path);
    expect(objs).toHaveLength(1);
    expect(objs[0]).toMatchObject({ kind: 'chart', path: 'xl/charts/chart1.xml', anchor: { from: { col: 12, row: 1 }, ext: { cx: 5400000, cy: 2700000 } } });
    const chart = readChart(wb.pkg!.text('xl/charts/chart1.xml')!);
    expect(chart.title).toBe('Weight');
    expect(chart.groups[0]).toMatchObject({ type: 'bar', dir: 'col', grouping: 'clustered' });
    const vals = resolveRef(wb, chart.groups[0]!.series[0]!.val);
    expect(vals.slice(0, 3)).toEqual([574, 611, 648]);
    const data = chartData(wb, chart, ['#4472C4']);
    expect(data.series[0]!.name).toBe('Weight (kg)');
    expect(data.cats).toHaveLength(10);
    sheet.setValue(1, 4, 9);
    expect(chartData(wb, chart, ['#4472C4']).series[0]!.values[0]).toBe(9);
  });

  it('reads pictures with twoCellAnchor and cached chart values without references', () => {
    const pkg = new OpcPackage();
    pkg.setText('xl/drawings/drawing1.xml', '<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:r="r"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>');
    pkg.setText('xl/drawings/_rels/drawing1.xml.rels', '<Relationships><Relationship Id="rId1" Type="image" Target="../media/image1.png"/></Relationships>');
    const objs = readDrawing(pkg, 'xl/drawings/drawing1.xml');
    expect(objs).toEqual([{ kind: 'image', name: 'Logo', path: 'xl/media/image1.png', anchor: { from: { col: 1, colOff: 9525, row: 2, rowOff: 0 }, to: { col: 4, colOff: 0, row: 8, rowOff: 0 } } }]);
    const chart = readChart('<c:chartSpace xmlns:c="c"><c:chart><c:plotArea><c:pieChart><c:ser><c:tx><c:v>Share</c:v></c:tx><c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat><c:val><c:numRef><c:f>Missing!$A$1:$A$2</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:pieChart></c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>');
    const data = chartData(createEmptyWorkbook(), chart, ['#000000']);
    expect(chart.legend).toBe('b');
    expect(data).toMatchObject({ title: 'Share', cats: ['A', 'B'], series: [{ name: 'Share', values: [3, 1] }] });
  });
});

describe('data validation lists', () => {
  it('finds list validations and expands literal and range sources', () => {
    const dvs = [{ ranges: [{ r1: 1, c1: 3, r2: 20, c2: 3 }], type: 'list', formula1: '"Open, Closed,Paid"' }];
    expect(listValidationAt(dvs, 5, 3)).toBe(dvs[0]);
    expect(listValidationAt(dvs, 0, 3)).toBeUndefined();
    expect(listItems(dvs[0]!, () => null)).toEqual(['Open', 'Closed', 'Paid']);
    expect(listItems({ ranges: [], type: 'list', formula1: '$A$1:$A$3' }, () => [['x'], [null], [3]])).toEqual(['x', '3']);
  });
});

describe('comments', () => {
  it('add / edit / delete with undo, written back and read again', async () => {
    const ed = await open(fixture('shipments.xlsx'));
    const sheet = ed.view.sheet;
    const ops = ed.editing.ops;
    expect(setComment(ops, sheet, 1, 1, 'Check origin', 'Tester')).toBe(true);
    expect(setComment(ops, sheet, 3, 2, 'Second & <note>', 'Tester')).toBe(true);
    expect(sheet.comments.map((c) => c.text)).toEqual(['Check origin', 'Second & <note>']);
    ed.undo();
    expect(sheet.comments).toHaveLength(1);
    ed.redo();
    setComment(ops, sheet, 1, 1, 'Edited', 'Someone else');
    expect(sheet.comments[0]).toMatchObject({ row: 1, col: 1, text: 'Edited', author: 'Tester' });
    const bytes = await ed.save();
    const back = readXlsx(bytes);
    const s2 = back.getSheet('Shipments')!;
    expect(s2.comments.map((c) => [c.row, c.col, c.author, c.text])).toEqual([[1, 1, 'Tester', 'Edited'], [3, 2, 'Tester', 'Second & <note>']]);
    const pkg = back.pkg!;
    const vml = pkg.paths().find((p) => p.endsWith('.vml'))!;
    expect(pkg.text(vml)).toContain('<x:Row>3</x:Row>');
    expect(pkg.text('[Content_Types].xml')).toContain('spreadsheetml.comments+xml');
    expect(pkg.text(s2.partPath)).toMatch(/<legacyDrawing [^>]*r:id="rId\d+"/);
    // Deleting every comment removes the parts again.
    await ed.load(bytes);
    const s3 = ed.view.sheet;
    setComment(ed.editing.ops, s3, 1, 1, null, '');
    setComment(ed.editing.ops, s3, 3, 2, null, '');
    const p3 = readXlsx(await ed.save()).pkg!;
    expect(p3.paths().some((p) => /comments\d*\.xml$/.test(p) || p.endsWith('.vml'))).toBe(false);
    expect(p3.text('xl/worksheets/sheet1.xml')).not.toContain('legacyDrawing');
    ed.destroy();
  });
});
