import { describe, expect, it } from 'vitest';
import { parseHtmlTable, r1c1ToA1 } from './clipboard';
import { makeEnv } from './testUtil';
import { Transfer } from './transfer';

const q = (o: unknown): string => JSON.stringify(o).replace(/"/g, '&quot;');
const GS =
  '<google-sheets-html-origin><table data-sheets-root="1"><tbody><tr>' +
  `<td data-sheets-value="${q({ 1: 3, 3: 1234.5 })}" data-sheets-numberformat="${q({ 1: 4, 2: '"$"#,##0.00', 3: 1 })}">$1,234.50</td>` +
  `<td data-sheets-value="${q({ 1: 3, 3: 2469 })}" data-sheets-formula="=R[0]C[-1]*2">2469</td></tr><tr>` +
  `<td data-sheets-value="${q({ 1: 3, 3: 0.25 })}" data-sheets-numberformat="${q({ 1: 3, 2: '0%' })}">25%</td>` +
  `<td data-sheets-value="${q({ 1: 3, 3: 45000 })}" data-sheets-numberformat="${q({ 1: 5 })}">3/15/2023</td>` +
  '</tr></tbody></table>';

describe('Google Sheets HTML paste', () => {
  it('converts R1C1 formulas', () => {
    expect(r1c1ToA1('R[0]C[-1]*2', 4, 3)).toBe('C5*2');
    expect(r1c1ToA1('SUM(R1C1:R[2]C)+RC[1]', 0, 0)).toBe('SUM($A$1:A3)+B1');
    expect(r1c1ToA1('"R1C1"&Sheet2!R2C3&ROUND(1,0)', 0, 0)).toBe('"R1C1"&Sheet2!$C$2&ROUND(1,0)');
    expect(r1c1ToA1('R[-1]C', 0, 0)).toBe('#REF!');
  });

  it('keeps number formats and formulas', () => {
    const g = parseHtmlTable(GS)!;
    expect(g.rows[0]![0]).toMatchObject({ num: 1234.5, style: { numFmt: '"$"#,##0.00' } });
    expect(g.rows[0]![1]!.formulaR1C1).toBe('R[0]C[-1]*2');
    expect(g.rows[1]![1]!.style?.numFmt).toBe('m/d/yyyy');
    const e = makeEnv();
    const tr = new Transfer(e.ctx, e.ops);
    e.view.setSelection({ ranges: [{ r1: 20, c1: 12, r2: 20, c2: 12 }], active: { row: 20, col: 12 }, anchor: { row: 20, col: 12 } });
    tr.paste({ text: '', html: GS });
    expect(e.sheet.getFormula(20, 13)).toBe('M21*2');
    expect(e.sheet.getValue(20, 13)).toBe(2469);
    expect(e.wb.styles.resolve(e.sheet.getStyle(20, 12)).numFmt).toBe('"$"#,##0.00');
    expect(e.wb.styles.resolve(e.sheet.getStyle(21, 12)).numFmt).toBe('0%');
    expect(e.wb.styles.isDate(e.sheet.getStyle(21, 13))).toBe(true);
  });
});
