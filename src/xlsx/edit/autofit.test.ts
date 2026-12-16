import { describe, expect, it } from 'vitest';
import { makeEnv } from './testUtil';

describe('row auto-fit', () => {
  it('wrap and font size grow the row, undo restores; custom heights are kept', () => {
    const e = makeEnv();
    const long = 'This is a long sentence that will not fit into one narrow column at all';
    e.ops.setEntry(4, 0, long);
    const def = e.view.rows.size(4);
    e.ops.applyPatch([{ r1: 4, c1: 0, r2: 4, c2: 0 }], { alignment: { wrapText: true } });
    e.view.invalidateLayout();
    expect(e.view.rows.size(4)).toBeGreaterThan(def * 2);
    e.undo.undo();
    e.view.invalidateLayout();
    expect(e.view.rows.size(4)).toBe(def);
    e.ops.setEntry(6, 0, 'Big');
    e.ops.applyPatch([{ r1: 6, c1: 0, r2: 6, c2: 0 }], { font: { sz: 36 } });
    e.view.invalidateLayout();
    expect(e.view.rows.size(6)).toBeGreaterThanOrEqual(58);
    // back to 11pt: the row shrinks to the default again
    e.ops.applyPatch([{ r1: 6, c1: 0, r2: 6, c2: 0 }], { font: { sz: 11 } });
    e.view.invalidateLayout();
    expect(e.view.rows.size(6)).toBe(def);
    e.sheet.rows.set(8, { ht: 12, customHeight: true });
    e.ops.setEntry(8, 0, 'x');
    e.ops.applyPatch([{ r1: 8, c1: 0, r2: 8, c2: 0 }], { font: { sz: 30 } });
    expect(e.sheet.rows.get(8)).toMatchObject({ ht: 12, customHeight: true });
  });

  it('on first display, rows without a stored height fit large rich runs', async () => {
    const { createEmptyWorkbook } = await import('../model');
    const { SheetView } = await import('../view/sheetView');
    const wb = createEmptyWorkbook();
    const s = wb.sheets[0]!;
    s.setRichText(0, 0, [{ text: 'plain ' }, { text: 'big', font: { sz: 16 } }]);
    s.setValue(1, 0, 'normal');
    makeEnv(); // canvas stub
    const v = new SheetView(wb);
    v.setSheet(s);
    v.invalidateLayout();
    expect(v.rows.size(0)).toBeGreaterThan(v.rows.size(1));
    expect(s.rows.get(1)).toBeUndefined();
  });
});
