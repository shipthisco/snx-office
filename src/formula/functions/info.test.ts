import { describe, expect, it } from 'vitest';
import { TestWorkbook } from '../test-host';

function wb(): TestWorkbook {
  const w = new TestWorkbook(['Sheet1', 'Other']);
  w.set({ A1: 1, A2: 'text', A3: true, A4: '=1/0', A5: '=NA()', A6: '=""', A8: 4, A9: '=A1*2', 'Other!A1': 1 });
  w.engine.rebuild();
  return w;
}

describe('IS functions', () => {
  const w = wb();
  it.each([
    ['ISBLANK(A7)', true],
    ['ISBLANK(A6)', false],
    ['ISBLANK(A1)', false],
    ['ISNUMBER(A1)', true],
    ['ISNUMBER(A2)', false],
    ['ISNUMBER("1")', false],
    ['ISTEXT(A2)', true],
    ['ISTEXT(A6)', true],
    ['ISTEXT(A1)', false],
    ['ISNONTEXT(A7)', true],
    ['ISNONTEXT(A2)', false],
    ['ISLOGICAL(A3)', true],
    ['ISLOGICAL(1)', false],
    ['ISERROR(A4)', true],
    ['ISERROR(A5)', true],
    ['ISERROR(A1)', false],
    ['ISERR(A4)', true],
    ['ISERR(A5)', false],
    ['ISNA(A5)', true],
    ['ISNA(A4)', false],
    ['ISEVEN(A8)', true],
    ['ISEVEN(-3.5)', false],
    ['ISEVEN(A7)', true],
    ['ISODD(3.9)', true],
    ['ISODD(A2)', '#VALUE!'],
    ['ISODD(TRUE)', '#VALUE!'],
    ['ISODD("5")', true],
    ['ISREF(A1)', true],
    ['ISREF(A1:B2)', true],
    ['ISREF(1)', false],
    ['ISFORMULA(A9)', true],
    ['ISFORMULA(A1)', false],
    ['ISFORMULA(1)', '#VALUE!'],
  ])('%s = %s', (f, v) => expect(w.calc(f)).toBe(v));

  it('map element-wise over arrays in array context', () => {
    expect(w.calc('SUMPRODUCT(--ISNUMBER(A1:A9))')).toBe(3);
    expect(w.calc('ISERROR({1,#N/A})')).toEqual([[false, true]]);
  });
});

describe('NA, TYPE, N, ERROR.TYPE, SHEET(S)', () => {
  const w = wb();
  it.each([
    ['NA()', '#N/A'],
    ['TYPE(1)', 1],
    ['TYPE(A7)', 1],
    ['TYPE("x")', 2],
    ['TYPE(TRUE)', 4],
    ['TYPE(A4)', 16],
    ['TYPE(1/0)', 16],
    ['TYPE({1,2})', 64],
    ['N(A1)', 1],
    ['N(A2)', 0],
    ['N(A3)', 1],
    ['N(A4)', '#DIV/0!'],
    ['N(A7)', 0],
    ['N("7")', 0],
    ['N(A1:A3)', 1],
    ['ERROR.TYPE(A4)', 2],
    ['ERROR.TYPE(A5)', 7],
    ['ERROR.TYPE(#NULL!)', 1],
    ['ERROR.TYPE(1)', '#N/A'],
    ['SHEET()', 1],
    ['SHEET(Other!A1)', 2],
    ['SHEET("Other")', 2],
    ['SHEET("Nope")', '#N/A'],
    ['SHEETS()', 2],
    ['SHEETS(A1)', 1],
  ])('%s = %s', (f, v) => expect(w.calc(f)).toBe(v));

  it('IS functions recalc when their input changes', () => {
    const w2 = new TestWorkbook();
    w2.set({ A1: 1, B1: '=ISBLANK(A1)', B2: '=IF(ISNUMBER(A1),A1*2,"n/a")' });
    w2.engine.rebuild();
    expect(w2.get('B1')).toBe(false);
    w2.edit('A1', null);
    expect(w2.get('B1')).toBe(true);
    w2.edit('A1', 'x');
    expect(w2.get('B2')).toBe('n/a');
  });
});
