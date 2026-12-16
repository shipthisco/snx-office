import { describe, expect, it } from 'vitest';
import { TestWorkbook } from './test-host';
import { a1 } from './refs';

describe('FormulaEngine: build and incremental recalc', () => {
  it('computes chains in dependency order regardless of insertion order', () => {
    const w = new TestWorkbook();
    w.set({ C1: '=B1*2', B1: '=A1+1', A1: 5, D1: '=SUM(A1:C1)' });
    w.engine.rebuild();
    expect(w.get('B1')).toBe(6);
    expect(w.get('C1')).toBe(12);
    expect(w.get('D1')).toBe(23);
  });

  it('setCell recalcs only dependents and reports changed cells', () => {
    const w = new TestWorkbook();
    w.set({ A1: 1, A2: 2, B1: '=A1*10', B2: '=A2*10', C1: '=SUM(B1:B2)', D5: '=A2' });
    w.engine.rebuild();
    w.host.computeCount = 0;
    const changed = w.edit('A1', 3);
    expect(changed.sort()).toEqual(['Sheet1!B1', 'Sheet1!C1']);
    expect(w.host.computeCount).toBe(2);
    expect(w.get('C1')).toBe(50);
  });

  it('finds range dependents through the range index (small, tall, whole column, wide)', () => {
    const w = new TestWorkbook();
    w.set({
      AB1: '=SUM(A1:A10)',
      AB2: '=SUM(A1:A100000)',
      AB3: '=SUM(A:A)',
      AB4: '=SUM(A5:Z5)',
      AB6: '=SUM(5:5)',
      AB7: '=SUM(B1:B10)',
    });
    w.engine.rebuild();
    w.host.computeCount = 0;
    w.edit('A5', 7);
    expect(['AB1', 'AB2', 'AB3', 'AB4', 'AB6', 'AB7'].map((r) => w.get(r))).toEqual([7, 7, 7, 7, 7, 0]);
    expect(w.host.computeCount).toBe(5);
  });

  it('handles formulas added, changed and removed via setCell', () => {
    const w = new TestWorkbook();
    w.set({ A1: 2 });
    w.engine.rebuild();
    w.edit('B1', '=A1*2');
    expect(w.get('B1')).toBe(4);
    w.edit('C1', '=B1+1');
    expect(w.get('C1')).toBe(5);
    w.edit('B1', '=A1*3');
    expect(w.get('C1')).toBe(7);
    w.edit('B1', 100); // formula replaced by a value
    expect(w.get('C1')).toBe(101);
    w.edit('A1', 50); // old B1 formula must no longer be tracked
    expect(w.get('B1')).toBe(100);
    expect(w.engine.formulaCount).toBe(1);
  });

  it('tracks cross-sheet dependencies', () => {
    const w = new TestWorkbook(['Sheet1', 'Data Sheet']);
    w.set({ "'Data Sheet'!A1": 4, A1: "='Data Sheet'!A1*2", A2: "=SUM('data sheet'!A1:A3)" });
    w.engine.rebuild();
    expect(w.get('A1')).toBe(8);
    w.edit("'Data Sheet'!A2", 6);
    expect(w.get('A2')).toBe(10);
    w.edit("'Data Sheet'!A1", 1);
    expect(w.get('A1')).toBe(2);
  });

  it('tracks dependencies through defined names', () => {
    const w = new TestWorkbook();
    w.defineName('Total', 'Sheet1!$A$1:$A$3');
    w.set({ A1: 1, A2: 2, B1: '=SUM(Total)' });
    w.engine.rebuild();
    expect(w.get('B1')).toBe(3);
    w.edit('A3', 10);
    expect(w.get('B1')).toBe(13);
  });

  it('handles a 20k-long chain without stack overflow', () => {
    const w = new TestWorkbook();
    w.set('A1', 1);
    for (let r = 2; r <= 20000; r++) w.host.setRaw(a1(`A${r}`), `=A${r - 1}+1`);
    w.engine.rebuild();
    expect(w.get('A20000')).toBe(20000);
    w.edit('A1', 11);
    expect(w.get('A20000')).toBe(20010);
  });
});

describe('FormulaEngine: circular references', () => {
  it('evaluates cycles to 0 like Excel (no #CIRC! in files) and lists them', () => {
    const w = new TestWorkbook();
    w.set({ A1: '=B1+1', B1: '=A1+1', C1: '=A1*2', D1: 5 });
    w.engine.rebuild();
    expect(w.get('A1')).toBe(0);
    expect(w.get('B1')).toBe(0);
    expect(w.get('C1')).toBe(0);
    expect(w.engine.circularCells().length).toBe(2);
    w.edit('B1', '=D1');
    expect(w.get('B1')).toBe(5);
    expect(w.get('A1')).toBe(6);
    expect(w.get('C1')).toBe(12);
    expect(w.engine.circularCells()).toEqual([]);
  });

  it('detects self references, including via a range', () => {
    const w = new TestWorkbook();
    w.set({ A1: '=A1+1', B5: '=SUM(B1:B10)' });
    w.engine.rebuild();
    expect(w.get('A1')).toBe(0);
    expect(w.get('B5')).toBe(0);
    expect(w.engine.circularCells().length).toBe(2);
  });

  it('detects cycles created by an edit', () => {
    const w = new TestWorkbook();
    w.set({ A1: 1, B1: '=A1', C1: '=B1' });
    w.engine.rebuild();
    w.edit('A1', '=C1');
    expect(w.get('A1')).toBe(0);
    expect(w.get('C1')).toBe(0);
  });
});

describe('FormulaEngine: volatile functions', () => {
  it('recalcs volatile cells and their dependents on every setCell', () => {
    const w = new TestWorkbook();
    w.set({ A1: '=RAND()', B1: '=A1*1', Z1: 0 });
    w.engine.rebuild();
    const before = w.get('B1');
    w.host.computeCount = 0;
    w.edit('Z1', 1); // unrelated edit
    expect(w.host.computeCount).toBe(2);
    expect(w.get('B1')).toBe(w.get('A1'));
    expect(w.get('B1')).not.toBe(before);
  });

  it('INDIRECT reads cells that are recalculated in the same pass', () => {
    const w = new TestWorkbook();
    w.set({ A1: 1, B1: '=A1*2', C1: '=INDIRECT("B1")+1' });
    w.engine.rebuild();
    expect(w.get('C1')).toBe(3);
    w.edit('A1', 5);
    expect(w.get('C1')).toBe(11);
  });
});

describe('FormulaEngine: shift / rename / translate', () => {
  it('inserting rows shifts references and expands ranges', () => {
    const w = new TestWorkbook();
    w.set({ A1: 1, A2: 2, A3: 3, B1: '=SUM(A1:A3)', B2: '=A3*2', B3: '=$A$1', C10: '=A2' });
    w.engine.rebuild();
    const edits = w.engine.shift('Sheet1', 'row', 1, 2); // insert 2 rows before row 2
    const byFrom = Object.fromEntries(edits.map((e) => [`${e.from.row},${e.from.col}`, e]));
    expect(byFrom['0,1'].formula).toBe('SUM(A1:A5)');
    expect(byFrom['1,1']).toMatchObject({ formula: 'A5*2', addr: { row: 3, col: 1 } });
    expect(byFrom['2,1']).toBeUndefined(); // =$A$1 unchanged (row 0 < insert index)
    expect(byFrom['9,2']).toMatchObject({ formula: 'A4', addr: { row: 11, col: 2 } });
  });

  it('deleting rows produces #REF! and shrinks ranges', () => {
    const w = new TestWorkbook();
    w.set({ D1: '=A2+A5', D2: '=SUM(A1:A5)', D3: '=SUM(A2:A3)', D4: "=Sheet1!A2" });
    w.engine.rebuild();
    const edits = w.engine.shift('Sheet1', 'row', 1, -2); // delete rows 2-3
    const f = Object.fromEntries(edits.map((e) => [e.from.row, e.formula]));
    expect(f[0]).toBe('#REF!+A3');
    expect(f[1]).toBeUndefined(); // D2 itself deleted
    expect(f[2]).toBeUndefined(); // D3 itself deleted
    expect(f[3]).toBe('Sheet1!#REF!');
  });

  it('shift keeps the graph consistent and recalc refreshes values', () => {
    const w = new TestWorkbook();
    w.set({ A1: 1, A2: 2, A3: 3, B4: '=SUM(A1:A3)', B5: '=A3' });
    w.engine.rebuild();
    expect(w.get('B4')).toBe(6);
    // model: delete row 2 (index 1)
    const edits = w.engine.shift('Sheet1', 'row', 1, -1);
    w.host.sheets.get('Sheet1')?.clear();
    w.set({ A1: 1, A2: 3 });
    for (const e of edits) w.host.setRaw(e.addr, '=' + e.formula);
    w.engine.recalc();
    expect(w.get('B3')).toBe(4);
    expect(w.get('B4')).toBe(3);
    w.edit('A2', 10);
    expect(w.get('B3')).toBe(11);
    expect(w.get('B4')).toBe(10);
  });

  it('column insert/delete on another sheet only touches qualified refs', () => {
    const w = new TestWorkbook(['Sheet1', 'Other']);
    w.set({ A1: '=Other!B1+B1', 'Other!A1': '=B1' });
    w.engine.rebuild();
    const edits = w.engine.shift('Other', 'col', 0, 1);
    const sheet1 = edits.find((e) => e.addr.sheet === 'Sheet1');
    const other = edits.find((e) => e.addr.sheet === 'Other');
    expect(sheet1?.formula).toBe('Other!C1+B1');
    expect(other).toMatchObject({ formula: 'C1', addr: { row: 0, col: 1 } });
  });

  it('whole column/row refs', () => {
    const w = new TestWorkbook();
    w.set({ Z1: '=SUM(A:A)+SUM(3:3)+SUM(B:D)' });
    w.engine.rebuild();
    expect(w.engine.shift('Sheet1', 'row', 0, 1)[0].formula).toBe('SUM(A:A)+SUM(4:4)+SUM(B:D)');
  });

  it('renames sheets in references', () => {
    const w = new TestWorkbook(['Sheet1', 'Data']);
    w.set({ A1: '=Data!A1+SUM(data!B1:B2)', 'Data!A1': 3 });
    w.engine.rebuild();
    expect(w.get('A1')).toBe(3);
    const edits = w.engine.renameSheet('Data', 'My Data');
    expect(edits).toEqual([
      { addr: { sheet: 'Sheet1', row: 0, col: 0 }, from: { sheet: 'Sheet1', row: 0, col: 0 }, formula: "'My Data'!A1+SUM('My Data'!B1:B2)" },
    ]);
    w.host.renameSheet('Data', 'My Data');
    w.host.setRaw(a1('A1'), '=' + edits[0].formula);
    w.edit("'My Data'!A1", 9);
    expect(w.get('A1')).toBe(9);
  });

  it('translates relative references for copy/fill', () => {
    const w = new TestWorkbook();
    const e = w.engine;
    expect(e.translate('A1+$B$2+C$3+$D4', a1('E5'), a1('F7'))).toBe('B3+$B$2+D$3+$D6');
    expect(e.translate('SUM(A1:A3)', a1('B1'), a1('B2'))).toBe('SUM(A2:A4)');
    expect(e.translate('A1', a1('B2'), a1('A1'))).toBe('#REF!');
    expect(e.translate('SUM(A:A)', a1('B1'), a1('C9'))).toBe('SUM(B:B)');
    expect(e.translate('"A1"&a1', a1('A1'), a1('A2'))).toBe('"A1"&A2');
    expect(e.translate("'My Sheet'!A1 * 2", a1('A1'), a1('B1'))).toBe("'My Sheet'!B1 * 2");
  });
});

describe('moveRefsInFormula (cut & paste)', () => {
  it('moves refs fully inside the block, keeps others, handles sheets', async () => {
    const { moveRefsInFormula } = await import('./rewrite');
    const src = { r1: 1, c1: 4, r2: 1, c2: 4 }; // E2
    expect(moveRefsInFormula('E2*F2', 'S', 'S', 'S', src, 'S', 0, 9)).toBe('N2*F2');
    expect(moveRefsInFormula('SUM(E2:E5)', 'S', 'S', 'S', src, 'S', 0, 9)).toBe('SUM(E2:E5)');
    expect(moveRefsInFormula('$E$2+1', 'S', 'S', 'S', src, 'S', 2, 0)).toBe('$E$4+1');
    expect(moveRefsInFormula('S!E2', 'T', 'T', 'S', src, 'S', 0, 1)).toBe('S!F2');
    expect(moveRefsInFormula('E2', 'S', 'S', 'S', src, 'T', 0, 0)).toBe('T!E2');
    // a moved formula pasted onto another sheet keeps pointing at cells outside the block
    expect(moveRefsInFormula('F2', 'S', 'T', 'S', src, 'T', 0, 0)).toBe('S!F2');
  });
});
