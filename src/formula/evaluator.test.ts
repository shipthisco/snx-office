import { describe, expect, it } from 'vitest';
import { TestWorkbook } from './test-host';
import { numberToText, parseNumericText, compareScalars } from './values';

function wb(): TestWorkbook {
  const w = new TestWorkbook(['Sheet1', 'My Sheet']);
  w.set({
    A1: 1,
    A2: 2,
    A3: 3,
    B1: 'text',
    B2: '5',
    B3: true,
    C1: 10,
    C2: 20,
    C3: 30,
    'My Sheet!A1': 100,
    'My Sheet!B2': 7,
  });
  w.engine.rebuild();
  return w;
}

describe('coercion helpers', () => {
  it('parses numeric text', () => {
    expect(parseNumericText(' 1,000 ')).toBe(1000);
    expect(parseNumericText('50%')).toBe(0.5);
    expect(parseNumericText('$5')).toBe(5);
    expect(parseNumericText('-1e3')).toBe(-1000);
    expect(parseNumericText('abc')).toBeNull();
    expect(parseNumericText('')).toBeNull();
    expect(parseNumericText('2024-01-01')).toBe(45292);
  });
  it('formats numbers like General', () => {
    expect(numberToText(0.1 + 0.2)).toBe('0.3');
    expect(numberToText(1 / 3)).toBe('0.333333333333333');
    expect(numberToText(42)).toBe('42');
    expect(numberToText(1e21)).toBe('1E+21');
    expect(numberToText(-2.5)).toBe('-2.5');
  });
  it('orders types like Excel', () => {
    expect(compareScalars(1, 'a')).toBe(-1);
    expect(compareScalars('a', true)).toBe(-1);
    expect(compareScalars('ABC', 'abc')).toBe(0);
    expect(compareScalars(null, 0)).toBe(0);
    expect(compareScalars(null, '')).toBe(0);
    expect(compareScalars(null, false)).toBe(0);
  });
});

describe('evaluator: operators and coercion', () => {
  const w = wb();
  const c = (f: string, at?: string) => w.calc(f, at);
  it('does arithmetic with precedence', () => {
    expect(c('1+2*3')).toBe(7);
    expect(c('-2^2')).toBe(4);
    expect(c('2^3^2')).toBe(64);
    expect(c('50%')).toBe(0.5);
    expect(c('10/4')).toBe(2.5);
    expect(c('"3"+4')).toBe(7);
    expect(c('TRUE+1')).toBe(2);
    expect(c('Z99+1')).toBe(1);
    expect(c('B2*2')).toBe(10);
  });
  it('produces and propagates errors', () => {
    expect(c('1/0')).toBe('#DIV/0!');
    expect(c('"a"+1')).toBe('#VALUE!');
    expect(c('B1*2')).toBe('#VALUE!');
    expect(c('(1/0)+"a"')).toBe('#DIV/0!');
    expect(c('0^0')).toBe('#NUM!');
    expect(c('(-8)^(1/3)')).toBe('#NUM!');
    expect(c('NOSUCHFN(1)')).toBe('#NAME?');
    expect(c('UndefinedName')).toBe('#NAME?');
    expect(c('#N/A')).toBe('#N/A');
    expect(c('NoSheet!A1')).toBe('#REF!');
    expect(c('Sheet1:Sheet2!A1')).toBe('#REF!');
  });
  it('concatenates and compares', () => {
    expect(c('"a"&1&TRUE')).toBe('a1TRUE');
    expect(c('A1&""')).toBe('1');
    expect(c('Z99&"x"')).toBe('x');
    expect(c('"abc"="ABC"')).toBe(true);
    expect(c('1<"a"')).toBe(true);
    expect(c('"z"<TRUE')).toBe(true);
    expect(c('Z99=0')).toBe(true);
    expect(c('Z99=""')).toBe(true);
    expect(c('0.1+0.2=0.3')).toBe(true);
    expect(c('A1<>A2')).toBe(true);
    expect(c('A3>=3')).toBe(true);
  });
  it('reads cross-sheet and quoted sheet references', () => {
    expect(c("'My Sheet'!A1+1")).toBe(101);
    expect(c("'my sheet'!B2")).toBe(7);
    expect(c("SUM('My Sheet'!A1:B2)")).toBe(107);
  });
  it('returns arrays for multi-cell results in one-off evaluation', () => {
    expect(c('A1:A3')).toEqual([[1], [2], [3]]);
    expect(c('{1,2;3,4}')).toEqual([
      [1, 2],
      [3, 4],
    ]);
  });
  it('uses implicit intersection outside array context', () => {
    expect(c('A1:A3*2', 'Sheet1!D2')).toBe(4);
    expect(c('A1:A3*2', 'Sheet1!D9')).toBe('#VALUE!');
    expect(c('@A1:A3', 'Sheet1!D3')).toBe(3);
  });
  it('broadcasts arrays element-wise in array context', () => {
    expect(c('SUM(A1:A3*C1:C3)')).toBe(140);
    expect(c('SUM({1,2,3}*2)')).toBe(12);
    expect(c('SUM({1;2}*{10,20})')).toBe(90);
    expect(c('{1,2}+{10;20}')).toEqual([
      [11, 12],
      [21, 22],
    ]);
  });
  it('handles range and intersection operators', () => {
    expect(c('SUM(A1:A2:C3)')).toBe(1 + 2 + 3 + 5 + 10 + 20 + 30 - 5 + 0); // B2 is text in a ref -> ignored
    expect(c('A1:C3 B2:B3')).toEqual([['5'], [true]]);
    expect(c('A1:A3 C1:C3')).toBe('#NULL!');
    expect(c('SUM(A1:A3 A2:C2)')).toBe(2);
    expect(c('SUM((A1,C1))')).toBe(11);
  });
  it('supports defined names', () => {
    const w2 = wb();
    w2.defineName('Rate', 'Sheet1!$C$1').defineName('Data', 'Sheet1!$A$1:$A$3').defineName('Twice', '=Sheet1!$A$2*2');
    expect(w2.calc('Rate*2')).toBe(20);
    expect(w2.calc('SUM(Data)')).toBe(6);
    expect(w2.calc('Twice+1')).toBe(5);
  });
});

describe('essential functions', () => {
  const w = wb();
  const c = (f: string) => w.calc(f);
  it('SUM / AVERAGE / COUNT / MIN / MAX follow aggregate rules', () => {
    expect(c('SUM(A1:C3)')).toBe(66);
    expect(c('SUM(1,"2",TRUE)')).toBe(4);
    expect(c('SUM("x")')).toBe('#VALUE!');
    expect(c('SUM(A1,B2)')).toBe(1); // text in a reference is ignored
    expect(c('SUM(A1:A3,1/0)')).toBe('#DIV/0!');
    expect(c('AVERAGE(A1:A3)')).toBe(2);
    expect(c('AVERAGE(B1)')).toBe('#DIV/0!');
    expect(c('COUNT(A1:C3)')).toBe(6);
    expect(c('COUNT(1,"2","x",1/0)')).toBe(2);
    expect(c('MIN(A1:C3)')).toBe(1);
    expect(c('MAX(A1:C3,-5,100)')).toBe(100);
    expect(c('MAX(B1)')).toBe(0);
    expect(c('SUM(A:A)')).toBe(6);
    expect(c('SUM(1:1)')).toBe(11);
  });
  it('IF is lazy and handles missing args', () => {
    expect(c('IF(A1=1,"yes","no")')).toBe('yes');
    expect(c('IF(A1=2,"yes")')).toBe(false);
    expect(c('IF(A1=1,"ok",1/0)')).toBe('ok');
    expect(c('IF(A1=1,,2)')).toBe(0);
    expect(c('IF("x",1,2)')).toBe('#VALUE!');
    expect(c('SUM(IF(A1:A3>1,A1:A3,0))')).toBe(5);
  });
  it('IFERROR', () => {
    expect(c('IFERROR(1/0,"bad")')).toBe('bad');
    expect(c('IFERROR(5,"bad")')).toBe(5);
    expect(c('SUM(IFERROR(1/(A1:A3-2),0))')).toBe(0);
  });
  it('AND / OR / NOT', () => {
    expect(c('AND(TRUE,1,A1:A3)')).toBe(true);
    expect(c('AND(TRUE,0)')).toBe(false);
    expect(c('OR(FALSE,B3)')).toBe(true);
    expect(c('OR(B1)')).toBe('#VALUE!');
    expect(c('AND("x")')).toBe('#VALUE!');
    expect(c('NOT(0)')).toBe(true);
    expect(c('NOT({1,0})')).toEqual([[false, true]]);
  });
  it('CONCATENATE', () => {
    expect(c('CONCATENATE("a",1,TRUE,A2)')).toBe('a1TRUE2');
    expect(c('CONCATENATE("a",1/0)')).toBe('#DIV/0!');
  });
  it('OFFSET and INDIRECT return references', () => {
    expect(c('SUM(OFFSET(A1,1,0,2,1))')).toBe(5);
    expect(c('OFFSET(A1,2,2)')).toBe(30);
    expect(c('OFFSET(A1,-1,0)')).toBe('#REF!');
    expect(c('INDIRECT("C2")')).toBe(20);
    expect(c('SUM(INDIRECT("\'My Sheet\'!A1:B2"))')).toBe(107);
    expect(c('INDIRECT("nonsense!!")')).toBe('#REF!');
  });
  it('TODAY / NOW are serial numbers', () => {
    const today = c('TODAY()') as number;
    expect(Number.isInteger(today)).toBe(true);
    expect(today).toBeGreaterThan(45000);
    expect((c('NOW()') as number) - today).toBeLessThan(1);
    const r = c('RAND()') as number;
    expect(r).toBeGreaterThanOrEqual(0);
    expect(r).toBeLessThan(1);
  });
  it('checks argument counts', () => {
    expect(c('NOT(1,2)')).toBe('#VALUE!');
    expect(c('IFERROR(1)')).toBe('#VALUE!');
  });
});

describe('evaluator: edge syntax', () => {
  const w = wb();
  it('handles spaced operators, qualified range endpoints and strings that look like refs', () => {
    expect(w.calc('A1 + A2')).toBe(3);
    expect(w.calc('SUM( A1 , A2 )')).toBe(3);
    expect(w.calc('SUM(Sheet1!A1:Sheet1!A3)')).toBe(6);
    expect(w.calc('"Sheet1!A1"')).toBe('Sheet1!A1');
    expect(w.calc('sum(a1:a3)')).toBe(6);
    expect(w.calc('_xlfn.IFERROR(1/0,2)')).toBe(2);
  });
});
