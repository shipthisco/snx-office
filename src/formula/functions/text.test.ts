import { describe, expect, it } from 'vitest';
import { TestWorkbook } from '../test-host';
import './index';

function wb(): TestWorkbook {
  const w = new TestWorkbook();
  w.set({ A1: 'Hello', A2: 'World', A3: null, A4: 42, B1: 'a', B2: 'b', B3: 'c', C1: 'apple pie' });
  w.engine.rebuild();
  return w;
}

describe('text functions', () => {
  const w = wb();
  const c = (f: string) => w.calc(f);
  it('joins text', () => {
    expect(c('CONCAT(A1," ",A2)')).toBe('Hello World');
    expect(c('CONCAT(B1:B3)')).toBe('abc');
    expect(c('CONCATENATE("a",1,TRUE)')).toBe('a1TRUE');
    expect(c('TEXTJOIN(", ",TRUE,A1:A4)')).toBe('Hello, World, 42');
    expect(c('TEXTJOIN("-",FALSE,A1:A3)')).toBe('Hello-World-');
    expect(c('TEXTJOIN({"+","="},TRUE,1,2,3)')).toBe('1+2=3');
  });
  it('slices', () => {
    expect(c('LEFT("abcdef",3)')).toBe('abc');
    expect(c('LEFT("abc")')).toBe('a');
    expect(c('RIGHT("abcdef",2)')).toBe('ef');
    expect(c('RIGHT("abc",0)')).toBe('');
    expect(c('MID("abcdef",2,3)')).toBe('bcd');
    expect(c('MID("abc",5,2)')).toBe('');
    expect(c('MID("abc",0,2)')).toBe('#VALUE!');
    expect(c('LEFT("abc",-1)')).toBe('#VALUE!');
    expect(c('LEN("héllo")')).toBe(5);
    expect(c('LEN(A4)')).toBe(2);
    expect(c('LEFT(1234.5,2)')).toBe('12');
  });
  it('changes case and whitespace', () => {
    expect(c('UPPER("abc")')).toBe('ABC');
    expect(c('LOWER("ABC")')).toBe('abc');
    expect(c('PROPER("hello wORLD 2-way it\'s")')).toBe("Hello World 2-Way It'S");
    expect(c('TRIM("  a   b  ")')).toBe('a b');
    expect(c('CLEAN("a"&CHAR(9)&"b")')).toBe('ab');
  });
  it('substitutes and replaces', () => {
    expect(c('SUBSTITUTE("a-b-c","-","+")')).toBe('a+b+c');
    expect(c('SUBSTITUTE("a-b-c","-","+",2)')).toBe('a-b+c');
    expect(c('SUBSTITUTE("a-b-c","-","+",5)')).toBe('a-b-c');
    expect(c('REPLACE("abcdef",2,3,"X")')).toBe('aXef');
  });
  it('finds and searches', () => {
    expect(c('FIND("b","abcb")')).toBe(2);
    expect(c('FIND("b","abcb",3)')).toBe(4);
    expect(c('FIND("B","abc")')).toBe('#VALUE!');
    expect(c('SEARCH("B","abc")')).toBe(2);
    expect(c('SEARCH("p*e","apple pie")')).toBe(2);
    expect(c('SEARCH("?ie",C1)')).toBe(7);
    expect(c('SEARCH("~*","a*b")')).toBe(2);
    expect(c('SEARCH("z","abc")')).toBe('#VALUE!');
    expect(c('FIND("","abc")')).toBe(1);
  });
  it('formats with TEXT, DOLLAR, FIXED', () => {
    expect(c('TEXT(1234.567,"#,##0.00")')).toBe('1,234.57');
    expect(c('TEXT(0.25,"0%")')).toBe('25%');
    expect(c('TEXT(DATE(2024,3,5),"yyyy-mm-dd")')).toBe('2024-03-05');
    expect(c('TEXT(DATE(2024,3,5),"dddd")')).toBe('Tuesday');
    expect(c('TEXT("1234","#,##0")')).toBe('1,234');
    expect(c('TEXT("abc","0.0")')).toBe('abc');
    expect(c('TEXT(-5,"0;(0)")')).toBe('(5)');
    expect(c('DOLLAR(1234.567)')).toBe('$1,234.57');
    expect(c('DOLLAR(-1234.567,1)')).toBe('($1,234.6)');
    expect(c('DOLLAR(1234.567,-2)')).toBe('$1,200');
    expect(c('FIXED(1234.567)')).toBe('1,234.57');
    expect(c('FIXED(1234.567,1,TRUE)')).toBe('1234.6');
    expect(c('FIXED(-1234.567,0)')).toBe('-1,235');
  });
  it('converts values', () => {
    expect(c('VALUE("1,234.5")')).toBe(1234.5);
    expect(c('VALUE("50%")')).toBe(0.5);
    expect(c('VALUE("abc")')).toBe('#VALUE!');
    expect(c('VALUE("2024-01-01")')).toBe(45292);
    expect(c('NUMBERVALUE("1.234,5",",",".")')).toBe(1234.5);
    expect(c('NUMBERVALUE("12%")')).toBe(0.12);
    expect(c('NUMBERVALUE("1,2,3.4")')).toBe(123.4);
    expect(c('NUMBERVALUE("1.2.3")')).toBe('#VALUE!');
    expect(c('T("x")')).toBe('x');
    expect(c('T(1)')).toBe('');
  });
  it('handles characters and comparison', () => {
    expect(c('REPT("ab",3)')).toBe('ababab');
    expect(c('REPT("a",-1)')).toBe('#VALUE!');
    expect(c('EXACT("a","A")')).toBe(false);
    expect(c('EXACT("a","a")')).toBe(true);
    expect(c('CHAR(65)')).toBe('A');
    expect(c('CHAR(128)')).toBe('€');
    expect(c('CODE("A")')).toBe(65);
    expect(c('CODE("€")')).toBe(128);
    expect(c('UNICHAR(9731)')).toBe('☃');
    expect(c('UNICODE("☃")')).toBe(9731);
    expect(c('CHAR(0)')).toBe('#VALUE!');
  });
  it('TEXTBEFORE / TEXTAFTER', () => {
    expect(c('TEXTBEFORE("a-b-c","-")')).toBe('a');
    expect(c('TEXTBEFORE("a-b-c","-",2)')).toBe('a-b');
    expect(c('TEXTAFTER("a-b-c","-")')).toBe('b-c');
    expect(c('TEXTAFTER("a-b-c","-",-1)')).toBe('c');
    expect(c('TEXTAFTER("a-b-c","x")')).toBe('#N/A');
    expect(c('TEXTAFTER("a-b-c","x",,,,"none")')).toBe('none');
    expect(c('TEXTBEFORE("aXb","x",1,1)')).toBe('a');
  });
  it('maps over arrays and propagates errors', () => {
    expect(c('LEN({"a","bb";"ccc","dddd"})')).toEqual([
      [1, 2],
      [3, 4],
    ]);
    expect(c('UPPER(1/0)')).toBe('#DIV/0!');
    expect(c('LEFT("abc",1/0)')).toBe('#DIV/0!');
  });
});
