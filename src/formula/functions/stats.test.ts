import { describe, expect, it } from 'vitest';
import { TestWorkbook } from '../test-host';

function wb(cells: Record<string, string | number | boolean | null> = {}): TestWorkbook {
  const w = new TestWorkbook();
  w.set(cells);
  w.engine.rebuild();
  return w;
}

const nums = { A1: 2, A2: 4, A3: 4, A4: 4, A5: 5, A6: 5, A7: 7, A8: 9 };

describe('counting', () => {
  const w = wb({ A1: 1, A2: 'x', A3: true, A4: '=NA()', A5: '=""', A7: 0 });
  it('COUNTA counts non-blank values including errors and empty text', () => {
    expect(w.calc('COUNTA(A1:A7)')).toBe(6);
    expect(w.calc('COUNTA(1,"",FALSE)')).toBe(3);
    expect(w.calc('COUNTA(A20:A30)')).toBe(0);
  });
  it('COUNTBLANK counts blanks and empty text, including beyond the used range', () => {
    expect(w.calc('COUNTBLANK(A1:A7)')).toBe(2);
    expect(w.calc('COUNTBLANK(A1:A10)')).toBe(5);
    expect(w.calc('COUNTBLANK(A:A)')).toBe(1048576 - 5);
  });
});

describe('COUNTIF(S), AVERAGEIF(S), MAXIFS, MINIFS', () => {
  const w = wb({
    A1: 'east',
    A2: 'west',
    A3: 'East',
    A4: 'north',
    A5: null,
    A6: 'east',
    B1: 10,
    B2: 20,
    B3: 30,
    B4: '40',
    B5: 50,
    B6: '=1/0',
  });
  it('COUNTIF', () => {
    expect(w.calc('COUNTIF(A1:A6,"east")')).toBe(3);
    expect(w.calc('COUNTIF(A1:A6,"*st")')).toBe(4);
    expect(w.calc('COUNTIF(A1:A6,"<>east")')).toBe(3);
    expect(w.calc('COUNTIF(B1:B6,">15")')).toBe(3);
    expect(w.calc('COUNTIF(B1:B6,40)')).toBe(1); // numeric text matches equality
    expect(w.calc('COUNTIF(B1:B6,"#DIV/0!")')).toBe(1);
    expect(w.calc('COUNTIF(A1:A6,"")')).toBe(1);
    expect(w.calc('COUNTIF(A1:A10,"")')).toBe(5);
    expect(w.calc('COUNTIF(A:A,"<>")')).toBe(5);
    expect(w.calc('COUNTIF(C1:C3,"")')).toBe(3);
  });
  it('COUNTIF with array criteria returns an array', () => {
    expect(w.calc('SUMPRODUCT(COUNTIF(A1:A6,{"east","west"}))')).toBe(4);
  });
  it('COUNTIFS', () => {
    expect(w.calc('COUNTIFS(A1:A6,"east",B1:B6,">15")')).toBe(1);
    expect(w.calc('COUNTIFS(A1:A6,"east",B1:B5,">15")')).toBe('#VALUE!');
    expect(w.calc('COUNTIFS(A1:A10,"",B1:B10,"")')).toBe(4);
    expect(w.calc('COUNTIFS(A1:A6,"east")')).toBe(3);
  });
  it('AVERAGEIF(S)', () => {
    expect(w.calc('AVERAGEIF(A1:A4,"east",B1:B4)')).toBe(20);
    expect(w.calc('AVERAGEIF(B1:B5,">15")')).toBeCloseTo(100 / 3, 12); // text "40" is not averaged
    expect(w.calc('AVERAGEIF(A1:A4,"none",B1:B4)')).toBe('#DIV/0!');
    expect(w.calc('AVERAGEIF(A1:A6,"east",B1:B6)')).toBe('#DIV/0!'); // matched error cell
    expect(w.calc('AVERAGEIFS(B1:B5,A1:A5,"*t",B1:B5,"<25")')).toBe(15);
  });
  it('MAXIFS / MINIFS', () => {
    expect(w.calc('MAXIFS(B1:B5,A1:A5,"east")')).toBe(30);
    expect(w.calc('MINIFS(B1:B5,A1:A5,"east")')).toBe(10);
    expect(w.calc('MAXIFS(B1:B5,A1:A5,"zzz")')).toBe(0);
    expect(w.calc('MINIFS(B1:B5,A1:A5,"<>east",B1:B5,">0")')).toBe(20);
  });
  it('criteria referencing a blank cell match 0', () => {
    const w2 = wb({ A1: 0, A2: 1, A3: null, A4: 0 });
    expect(w2.calc('COUNTIF(A1:A4,C1)')).toBe(2);
  });
});

describe('central tendency and order statistics', () => {
  const w = wb(nums);
  it.each([
    ['MEDIAN(A1:A8)', 4.5],
    ['MEDIAN(1,2,3)', 2],
    ['MEDIAN(A20:A21)', '#NUM!'],
    ['MODE(A1:A8)', 4],
    ['MODE.SNGL(1,2,3)', '#N/A'],
    ['LARGE(A1:A8,1)', 9],
    ['LARGE(A1:A8,3)', 5],
    ['SMALL(A1:A8,2)', 4],
    ['SMALL(A1:A8,0)', '#NUM!'],
    ['SMALL(A1:A8,9)', '#NUM!'],
    ['RANK(5,A1:A8)', 3],
    ['RANK.EQ(5,A1:A8,1)', 5],
    ['RANK.AVG(4,A1:A8)', 6],
    ['RANK(3,A1:A8)', '#N/A'],
    ['PERCENTILE(A1:A8,0.5)', 4.5],
    ['PERCENTILE.INC({1,2,3,4},0.3)', 1.9],
    ['PERCENTILE.EXC({1,2,3,4},0.4)', 2],
    ['PERCENTILE.EXC({1,2,3,4},0.1)', '#NUM!'],
    ['PERCENTILE({1,2},1.5)', '#NUM!'],
    ['QUARTILE({1,2,4,7,8,9,10,12},1)', 3.5],
    ['QUARTILE.EXC({6,7,15,36,39,40,41,42,43,47,49},1)', 15],
    ['QUARTILE({1,2},5)', '#NUM!'],
    ['PERCENTRANK({1,2,3,4,5,6,7,8,9,10},4)', 0.333],
    ['PERCENTRANK.EXC({1,2,3,4,5,6,7,8,9,10},4)', 0.363],
    ['AVERAGEA(1,TRUE)', 1],
    ['MAXA({1,2})', 2],
  ])('%s = %s', (f, v) => {
    const r = w.calc(f);
    if (typeof v === 'number') expect(r).toBeCloseTo(v, 10);
    else expect(r).toBe(v);
  });

  it('MODE.MULT returns a column of all modes', () => {
    expect(w.calc('MODE.MULT(1,1,2,2,3)')).toEqual([[1], [2]]);
  });

  it('LARGE with an array k maps element-wise', () => {
    expect(w.calc('LARGE(A1:A8,{1,2})')).toEqual([[9, 7]]);
  });

  it('A-variants count text as 0 and booleans as 1 in ranges', () => {
    const w2 = wb({ A1: 2, A2: 'x', A3: true, A4: null });
    expect(w2.calc('AVERAGEA(A1:A4)')).toBe(1);
    expect(w2.calc('AVERAGE(A1:A4)')).toBe(2);
    expect(w2.calc('MINA(A1:A4)')).toBe(0);
  });

  it('errors in ranges propagate', () => {
    const w2 = wb({ A1: 1, A2: '=1/0' });
    expect(w2.calc('MEDIAN(A1:A2)')).toBe('#DIV/0!');
    expect(w2.calc('STDEV(A1:A2)')).toBe('#DIV/0!');
    expect(w2.calc('LARGE(A1:A2,1)')).toBe('#DIV/0!');
  });
});

describe('dispersion', () => {
  const w = wb(nums);
  it.each([
    ['STDEV.P(A1:A8)', 2],
    ['STDEVP(A1:A8)', 2],
    ['STDEV.S(A1:A8)', Math.sqrt(32 / 7)],
    ['STDEV(A1:A8)', Math.sqrt(32 / 7)],
    ['VAR.P(A1:A8)', 4],
    ['VAR(A1:A8)', 32 / 7],
    ['VAR.S(1)', '#DIV/0!'],
    ['VARP(1)', 0],
    ['DEVSQ(A1:A8)', 32],
    ['AVEDEV(A1:A8)', 1.5],
    ['GEOMEAN(2,8)', 4],
    ['GEOMEAN(2,-8)', '#NUM!'],
    ['HARMEAN(1,2,4)', 3 / 1.75],
    ['SKEW(3,4,5,2,3,4,5,6,4,7)', 0.359543071407],
    ['KURT(3,4,5,2,3,4,5,6,4,7)', -0.151799637208],
    ['STDEVA(1,TRUE)', 0],
  ])('%s = %s', (f, v) => {
    const r = w.calc(f);
    if (typeof v === 'number') expect(r).toBeCloseTo(v, 9);
    else expect(r).toBe(v);
  });
});

describe('regression and correlation', () => {
  const w = wb({ A1: 1, A2: 2, A3: 3, A4: 4, A5: 5, B1: 2, B2: 4.1, B3: 5.9, B4: 8.2, B5: 9.8 });
  it('SLOPE / INTERCEPT / FORECAST / RSQ / CORREL / COVARIANCE', () => {
    // x = 1..5, y = 2, 4.1, 5.9, 8.2, 9.8: Sxy = 19.7, Sxx = 10, Syy = 38.9
    expect(w.calc('SLOPE(B1:B5,A1:A5)')).toBeCloseTo(1.97, 10);
    expect(w.calc('INTERCEPT(B1:B5,A1:A5)')).toBeCloseTo(0.09, 10);
    expect(w.calc('FORECAST(6,B1:B5,A1:A5)')).toBeCloseTo(11.91, 10);
    expect(w.calc('FORECAST.LINEAR(6,B1:B5,A1:A5)')).toBeCloseTo(11.91, 10);
    expect(w.calc('CORREL(A1:A5,B1:B5)')).toBeCloseTo(19.7 / Math.sqrt(389), 12);
    expect(w.calc('PEARSON(A1:A5,B1:B5)')).toBeCloseTo(19.7 / Math.sqrt(389), 12);
    expect(w.calc('RSQ(B1:B5,A1:A5)')).toBeCloseTo((19.7 * 19.7) / 389, 12);
    expect(w.calc('COVARIANCE.P(A1:A5,B1:B5)')).toBeCloseTo(3.94, 10);
    expect(w.calc('COVARIANCE.S(A1:A5,B1:B5)')).toBeCloseTo(4.925, 10);
    expect(w.calc('CORREL(A1:A5,B1:B4)')).toBe('#N/A');
    expect(w.calc('SLOPE({1,1},{2,2})')).toBe('#DIV/0!');
  });
});

describe('normal distribution', () => {
  const w = wb();
  it.each([
    ['NORM.S.DIST(1,TRUE)', 0.841344746068543],
    ['NORM.S.DIST(0,FALSE)', 0.398942280401433],
    ['NORM.DIST(42,40,1.5,TRUE)', 0.908788780274132],
    ['NORM.DIST(42,40,1.5,FALSE)', 0.109340049783996],
    ['NORMSDIST(-3)', 0.00134989803163],
    ['NORM.S.INV(0.908789)', 1.33333467304411],
    ['NORM.INV(0.908789,40,1.5)', 42.0000020095667],
    ['NORM.S.INV(0.001)', -3.09023230616781],
    ['STANDARDIZE(42,40,1.5)', 4 / 3],
  ])('%s = %s', (f, v) => {
    expect(w.calc(f)).toBeCloseTo(v, 9);
  });
  it('domain errors', () => {
    expect(w.calc('NORM.S.INV(0)')).toBe('#NUM!');
    expect(w.calc('NORM.DIST(1,0,0,TRUE)')).toBe('#NUM!');
  });
});

describe('performance', () => {
  it('2,000 filled-down COUNTIFs over 10k rows rebuild within budget', () => {
    const w = new TestWorkbook();
    for (let r = 1; r <= 10000; r++) w.set(`A${r}`, `k${r % 500}`);
    for (let r = 1; r <= 2000; r++) w.set(`C${r}`, `=COUNTIF($A$1:$A$10000,"k${r % 500}")`);
    const t0 = performance.now();
    w.engine.rebuild();
    const dt = performance.now() - t0;
    expect(w.get('C1')).toBe(20);
    expect(dt).toBeLessThan(3000);
  });
  it('MEDIAN of 100k numbers', () => {
    const w = new TestWorkbook();
    for (let r = 1; r <= 100000; r++) w.set(`A${r}`, 100001 - r);
    w.engine.rebuild();
    const t0 = performance.now();
    expect(w.calc('MEDIAN(A:A)')).toBe(50000.5);
    expect(performance.now() - t0).toBeLessThan(200);
  });
});
