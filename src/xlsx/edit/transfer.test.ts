import { describe, expect, it } from 'vitest';
import { makeEnv } from './testUtil';
import { Transfer } from './transfer';

const sel = (r1: number, c1: number, r2 = r1, c2 = c1) => ({ ranges: [{ r1, c1, r2, c2 }], active: { row: r1, col: c1 }, anchor: { row: r1, col: c1 } });

describe('cut & paste updates dependents', () => {
  it('formulas pointing at the moved cell follow it (same and other sheet); undo restores', () => {
    const e = makeEnv();
    const other = e.wb.addSheet('Other');
    const tr = new Transfer(e.ctx, e.ops);
    e.ops.setEntry(1, 4, '41'); // E2
    e.ops.setEntry(1, 5, '28'); // F2
    e.ops.setEntry(1, 6, '=E2*F2'); // G2
    e.ops.setEntry(1, 7, '=SUM(E2:E5)'); // partially overlapping range: unchanged
    other.setFormula(0, 0, 'Sheet1!E2+1');
    e.calc.sheetsChanged();
    e.calc.cellChanged(other, 0, 0);
    expect(other.getValue(0, 0)).toBe(42);
    e.view.setSelection(sel(1, 4));
    const data = tr.copy(true)!;
    e.view.setSelection(sel(1, 13)); // N2
    tr.paste(data);
    expect(e.sheet.getFormula(1, 6)).toBe('N2*F2');
    expect(e.sheet.getValue(1, 6)).toBe(1148);
    expect(e.sheet.getFormula(1, 7)).toBe('SUM(E2:E5)');
    expect(other.getFormula(0, 0)).toBe('Sheet1!N2+1');
    expect(other.getValue(0, 0)).toBe(42);
    e.undo.undo();
    expect(e.sheet.getFormula(1, 6)).toBe('E2*F2');
    expect(e.sheet.getValue(1, 6)).toBe(1148);
    expect(other.getFormula(0, 0)).toBe('Sheet1!E2+1');
  });
});
