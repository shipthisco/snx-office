import { describe, expect, it } from 'vitest';
import { TestWorkbook } from '../test-host';

function wb(cells: Record<string, string | number | boolean | null> = {}): TestWorkbook {
  const w = new TestWorkbook(['Sheet1', 'Data']);
  w.set(cells);
  w.engine.rebuild();
  return w;
}

describe('rounding', () => {
  const w = wb();
  it.each([
    ['ROUND(2.675,2)', 2.68],
    ['ROUND(-2.5,0)', -3],
    ['ROUND(1234.567,-2)', 1200],
    ['ROUND(1.005,2)', 1.01],
    ['ROUNDUP(3.2,0)', 4],
    ['ROUNDUP(-3.2,0)', -4],
    ['ROUNDUP(0.1+0.2,1)', 0.3],
    ['ROUNDDOWN(3.99,1)', 3.9],
    ['ROUNDDOWN(-3.99,0)', -3],
    ['TRUNC(-8.9)', -8],
    ['TRUNC(8.987,2)', 8.98],
    ['INT(-8.9)', -9],
    ['MROUND(10,3)', 9],
    ['MROUND(-10,-3)', -9],
    ['MROUND(1.3,0.2)', 1.4],
    ['MROUND(5,-2)', '#NUM!'],
    ['CEILING(2.5,1)', 3],
    ['CEILING(-2.5,-2)', -4],
    ['CEILING(-2.5,2)', -2],
    ['CEILING(1.5,0.1)', 1.5],
    ['CEILING(2.5,-1)', '#NUM!'],
    ['FLOOR(2.5,1)', 2],
    ['FLOOR(-2.5,-2)', -2],
    ['FLOOR(-2.5,2)', -4],
    ['FLOOR(2.5,0)', '#DIV/0!'],
    ['FLOOR(2.5,-2)', '#NUM!'],
    ['CEILING.MATH(-5.5,2,1)', -6],
    ['CEILING.MATH(-5.5,2)', -4],
    ['CEILING.MATH(4.2)', 5],
    ['FLOOR.MATH(-5.5,2,1)', -4],
    ['FLOOR.MATH(-5.5,2)', -6],
    ['CEILING.PRECISE(-4.3,-2)', -4],
    ['FLOOR.PRECISE(4.3,-2)', 4],
    ['EVEN(1.5)', 2],
    ['EVEN(-1)', -2],
    ['ODD(2)', 3],
    ['ODD(-1.5)', -3],
    ['ROUND("x",1)', '#VALUE!'],
  ])('%s = %s', (f, v) => {
    expect(w.calc(f)).toBe(v);
  });
});

describe('arithmetic and powers', () => {
  const w = wb();
  it.each([
    ['ABS(-3)', 3],
    ['SIGN(-0.5)', -1],
    ['SIGN(0)', 0],
    ['MOD(3,2)', 1],
    ['MOD(-3,2)', 1],
    ['MOD(3,-2)', -1],
    ['MOD(5,0)', '#DIV/0!'],
    ['QUOTIENT(-10,3)', -3],
    ['QUOTIENT(1,0)', '#DIV/0!'],
    ['POWER(2,10)', 1024],
    ['POWER(0,0)', '#NUM!'],
    ['POWER(0,-1)', '#DIV/0!'],
    ['POWER(-8,0.5)', '#NUM!'],
    ['SQRT(16)', 4],
    ['SQRT(-1)', '#NUM!'],
    ['EXP(0)', 1],
    ['LN(1)', 0],
    ['LN(0)', '#NUM!'],
    ['LOG(8,2)', 3],
    ['LOG(100)', 2],
    ['LOG(10,1)', '#DIV/0!'],
    ['LOG10(1000)', 3],
    ['FACT(5)', 120],
    ['FACT(5.9)', 120],
    ['FACT(-1)', '#NUM!'],
    ['FACTDOUBLE(7)', 105],
    ['COMBIN(8,2)', 28],
    ['COMBIN(2,3)', '#NUM!'],
    ['COMBINA(4,3)', 20],
    ['PERMUT(100,3)', 970200],
    ['GCD(24,36)', 12],
    ['GCD(5,0)', 5],
    ['GCD(-1,2)', '#NUM!'],
    ['LCM(4,6)', 12],
    ['LCM(4,0)', 0],
    ['MULTINOMIAL(2,3,4)', 1260],
    ['PRODUCT(2,3,4)', 24],
    ['PRODUCT()', '#VALUE!'],
    ['SUMSQ(3,4)', 25],
    ['SQRTPI(1)', Math.sqrt(Math.PI)],
  ])('%s = %s', (f, v) => {
    const r = w.calc(f);
    if (typeof v === 'number') expect(r).toBeCloseTo(v, 10);
    else expect(r).toBe(v);
  });

  it('PI and trig', () => {
    expect(w.calc('PI()')).toBe(Math.PI);
    expect(w.calc('SIN(PI()/2)')).toBe(1);
    expect(w.calc('DEGREES(PI())')).toBe(180);
    expect(w.calc('RADIANS(180)')).toBe(Math.PI);
    expect(w.calc('ATAN2(1,1)')).toBeCloseTo(Math.PI / 4, 12);
    expect(w.calc('ATAN2(0,0)')).toBe('#DIV/0!');
    expect(w.calc('ASIN(2)')).toBe('#NUM!');
    expect(w.calc('ACOSH(0.5)')).toBe('#NUM!');
    expect(w.calc('ATANH(1)')).toBe('#NUM!');
    expect(w.calc('COT(0)')).toBe('#DIV/0!');
    expect(w.calc('COSH(0)')).toBe(1);
    expect(w.calc('ACOT(1)')).toBeCloseTo(Math.PI / 4, 12);
  });

  it('lifted functions map over arrays and propagate errors', () => {
    expect(w.calc('ABS({-1,2;-3,4})')).toEqual([
      [1, 2],
      [3, 4],
    ]);
    expect(w.calc('ROUND({1.25,2.35},1)')).toEqual([[1.3, 2.4]]);
    expect(w.calc('SQRT(1/0)')).toBe('#DIV/0!');
  });

  it('PRODUCT and SUMSQ follow aggregate rules over ranges', () => {
    const w2 = wb({ A1: 2, A2: 'x', A3: true, A4: 5 });
    expect(w2.calc('PRODUCT(A1:A4)')).toBe(10);
    expect(w2.calc('SUMSQ(A1:A4)')).toBe(29);
    expect(w2.calc('PRODUCT(A10:A12)')).toBe(0);
  });

  it('RANDBETWEEN stays in bounds and is volatile', () => {
    for (let i = 0; i < 50; i++) {
      const r = w.calc('RANDBETWEEN(1,3)') as number;
      expect([1, 2, 3]).toContain(r);
    }
    expect(w.calc('RANDBETWEEN(5,1)')).toBe('#NUM!');
  });

  it('SUMX2MY2 family', () => {
    expect(w.calc('SUMX2MY2({2,3},{1,2})')).toBe(3 + 5);
    expect(w.calc('SUMX2PY2({2,3},{1,2})')).toBe(5 + 13);
    expect(w.calc('SUMXMY2({2,3},{1,1})')).toBe(1 + 4);
    expect(w.calc('SUMXMY2({2,3},{1})')).toBe('#N/A');
  });
});

describe('SUMIF / SUMIFS / SUMPRODUCT', () => {
  const data = {
    A1: 'apple',
    A2: 'banana',
    A3: 'apple',
    A4: 'cherry',
    A5: null,
    B1: 10,
    B2: 20,
    B3: 30,
    B4: 'n/a',
    B5: 50,
    C1: 1,
    C2: 2,
    C3: 3,
    C4: 4,
    C5: 5,
  };
  const w = wb(data);
  it('SUMIF basics', () => {
    expect(w.calc('SUMIF(A1:A5,"apple",B1:B5)')).toBe(40);
    expect(w.calc('SUMIF(A1:A5,"a*",B1:B5)')).toBe(40);
    expect(w.calc('SUMIF(B1:B5,">15")')).toBe(100);
    expect(w.calc('SUMIF(A1:A5,"",C1:C5)')).toBe(5);
    expect(w.calc('SUMIF(A1:A5,"<>apple",C1:C5)')).toBe(11);
    expect(w.calc('SUMIF(A:A,"apple",B:B)')).toBe(40);
  });
  it('SUMIF sum_range is resized from its top-left', () => {
    expect(w.calc('SUMIF(A1:A5,"apple",B1)')).toBe(40);
  });
  it('SUMIF propagates errors only from matched sum cells', () => {
    const w2 = wb({ A1: 1, A2: 2, B1: 5, B2: '=1/0' });
    expect(w2.calc('SUMIF(A1:A2,1,B1:B2)')).toBe(5);
    expect(w2.calc('SUMIF(A1:A2,2,B1:B2)')).toBe('#DIV/0!');
  });
  it('SUMIF with an array criteria in array context', () => {
    expect(w.calc('SUMPRODUCT(SUMIF(A1:A5,{"apple","banana"},B1:B5))')).toBe(60);
  });
  it('SUMIFS', () => {
    expect(w.calc('SUMIFS(C1:C5,A1:A5,"apple",B1:B5,">15")')).toBe(3);
    expect(w.calc('SUMIFS(C1:C5,A1:A5,"apple")')).toBe(4);
    expect(w.calc('SUMIFS(C1:C5,A1:A4,"apple")')).toBe('#VALUE!');
    expect(w.calc('SUMIFS(C1:C5,A1:A5)')).toBe('#VALUE!');
    expect(w.calc('SUMIFS(C:C,A:A,"<>",B:B,"<50")')).toBe(6);
  });
  it('criteria from a cell, recalculated on edit', () => {
    const w2 = wb({ ...data, E1: 'banana', F1: '=SUMIF(A1:A5,E1,B1:B5)' });
    expect(w2.get('F1')).toBe(20);
    w2.edit('E1', 'cherry');
    expect(w2.get('F1')).toBe(0);
    w2.edit('B2', 7);
    w2.edit('E1', 'banana');
    expect(w2.get('F1')).toBe(7);
  });
  it('SUMPRODUCT', () => {
    expect(w.calc('SUMPRODUCT(B1:B3,C1:C3)')).toBe(140);
    expect(w.calc('SUMPRODUCT(B1:B5,C1:C5)')).toBe(140 + 250);
    expect(w.calc('SUMPRODUCT((A1:A3="apple")*B1:B3)')).toBe(40);
    expect(w.calc('SUMPRODUCT((A1:A5="apple")*B1:B5)')).toBe('#VALUE!'); // "n/a"*FALSE, as in Excel
    expect(w.calc('SUMPRODUCT(--(A1:A5="apple"),B1:B5)')).toBe(40);
    expect(w.calc('SUMPRODUCT(B1:B3,C1:C2)')).toBe('#VALUE!');
    expect(w.calc('SUMPRODUCT({1,2,3})')).toBe(6);
    expect(w.calc('SUMPRODUCT(A:A,C:C)')).toBe(0);
    const w2 = wb({ A1: 1, A2: '=NA()', B1: 2 });
    expect(w2.calc('SUMPRODUCT(A1:A2,B1:B2)')).toBe('#N/A');
  });
});

describe('SUBTOTAL', () => {
  it('dispatches by code and skips nested subtotals', () => {
    const w = wb({ A1: 1, A2: 2, A3: '=SUBTOTAL(9,A1:A2)', A4: 4, A5: '=SUBTOTAL(9,A1:A4)', A6: '=SUBTOTAL(101,A1:A4)' });
    expect(w.get('A3')).toBe(3);
    expect(w.get('A5')).toBe(7);
    expect(w.get('A6')).toBeCloseTo(7 / 3, 12);
    expect(w.calc('SUBTOTAL(2,A1:A5)')).toBe(3);
    expect(w.calc('SUBTOTAL(4,A1:A5)')).toBe(4);
    expect(w.calc('SUBTOTAL(12,A1:A5)')).toBe('#VALUE!');
  });
});

describe('performance', () => {
  it('SUMIFS over 100k rows evaluates quickly', () => {
    const w = new TestWorkbook();
    for (let r = 1; r <= 100000; r++) {
      w.set(`A${r}`, r % 3 === 0 ? 'east' : 'west');
      w.set(`B${r}`, r);
      w.set(`C${r}`, r % 10);
    }
    w.engine.rebuild();
    const t0 = performance.now();
    const v = w.calc('SUMIFS(B:B,A:A,"east",C:C,">5")');
    const dt = performance.now() - t0;
    let expected = 0;
    for (let r = 1; r <= 100000; r++) if (r % 3 === 0 && r % 10 > 5) expected += r;
    expect(v).toBe(expected);
    expect(dt).toBeLessThan(250);
  });
});
