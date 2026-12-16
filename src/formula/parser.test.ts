import { describe, expect, it } from 'vitest';
import { parseFormula, FormulaSyntaxError, type Node } from './parser';
import { tokenize } from './tokenizer';
import { colToLetters, formatRef, lettersToCol, quoteSheet } from './refs';

function show(n: Node): string {
  switch (n.t) {
    case 'num':
      return String(n.v);
    case 'str':
      return JSON.stringify(n.v);
    case 'bool':
      return n.v ? 'TRUE' : 'FALSE';
    case 'err':
      return n.v;
    case 'ref':
      return formatRef(n.ref);
    case 'name':
      return n.name;
    case 'func':
      return `${n.name}(${n.args.map(show).join(',')})`;
    case 'un':
      return n.op === '%' ? `(${show(n.a)}%)` : `(${n.op}${show(n.a)})`;
    case 'bin':
      return `(${show(n.a)}${n.op === ' ' ? '␣' : n.op}${show(n.b)})`;
    case 'arr':
      return JSON.stringify(n.v);
    case 'union':
      return `U(${n.items.map(show).join(',')})`;
    case 'missing':
      return '_';
  }
}

const p = (s: string): string => show(parseFormula(s));

describe('refs', () => {
  it('converts column letters', () => {
    expect(colToLetters(0)).toBe('A');
    expect(colToLetters(25)).toBe('Z');
    expect(colToLetters(26)).toBe('AA');
    expect(colToLetters(16383)).toBe('XFD');
    expect(lettersToCol('XFD')).toBe(16383);
    expect(lettersToCol('aa')).toBe(26);
  });
  it('quotes sheet names when needed', () => {
    expect(quoteSheet('Sheet1')).toBe('Sheet1');
    expect(quoteSheet('My Sheet')).toBe("'My Sheet'");
    expect(quoteSheet("O'Brien")).toBe("'O''Brien'");
    expect(quoteSheet('A1')).toBe("'A1'");
    expect(quoteSheet('2024')).toBe("'2024'");
  });
});

describe('tokenizer', () => {
  it('recognises reference forms', () => {
    const kinds = (s: string) => tokenize(s).map((t) => (t.type === 'ref' ? `${t.type}:${t.ref?.kind}` : t.type));
    expect(kinds('A1')).toEqual(['ref:cell']);
    expect(kinds('$A$1:B$2')).toEqual(['ref:area']);
    expect(kinds('A:C')).toEqual(['ref:cols']);
    expect(kinds('1:3')).toEqual(['ref:rows']);
    expect(kinds("'My Sheet'!A1")).toEqual(['ref:cell']);
    expect(kinds('Sheet2!B2:C3')).toEqual(['ref:area']);
    expect(kinds('LOG10(1)')).toEqual(['func', 'lparen', 'num', 'rparen']);
    expect(kinds('ABC12X')).toEqual(['name']);
    expect(kinds('_xlfn.STDEV.S(A1)')).toEqual(['func', 'lparen', 'ref:cell', 'rparen']);
  });
  it('normalises reversed areas and keeps abs flags', () => {
    const t = tokenize('B$3:$A1')[0];
    expect(t.ref).toMatchObject({ r1: 0, r2: 2, c1: 0, c2: 1, ar1: false, ar2: true, ac1: true, ac2: false });
  });
  it('rejects out-of-range cells as names', () => {
    expect(tokenize('XFE1')[0].type).toBe('name');
    expect(tokenize('A1048577')[0].type).toBe('name');
  });
  it('reads 3D references', () => {
    const t = tokenize('Sheet1:Sheet3!A1')[0];
    expect(t.type).toBe('ref');
    expect(t.ref?.sheet).toBe('Sheet1');
    expect(t.ref?.sheet2).toBe('Sheet3');
  });
  it('reads strings with escaped quotes and error literals', () => {
    const toks = tokenize('"a""b"&#N/A');
    expect(toks[0]).toMatchObject({ type: 'str', text: 'a"b' });
    expect(toks[2]).toMatchObject({ type: 'err', text: '#N/A' });
  });
});

describe('parser', () => {
  it('honours Excel precedence', () => {
    expect(p('1+2*3')).toBe('(1+(2*3))');
    expect(p('-2^2')).toBe('((-2)^2)');
    expect(p('2^3^2')).toBe('((2^3)^2)');
    expect(p('50%*2')).toBe('((50%)*2)');
    expect(p('1+2&"x"')).toBe('((1+2)&"x")');
    expect(p('A1&B1=C1')).toBe('((A1&B1)=C1)');
    expect(p('1<2=TRUE')).toBe('((1<2)=TRUE)');
    expect(p('A1:B2 B1:C3')).toBe('(A1:B2␣B1:C3)');
    expect(p('A1:INDEX(B:B,2)')).toBe('(A1:INDEX(B:B,2))');
    expect(p('=1 + 2')).toBe('(1+2)');
  });
  it('parses functions, missing args, arrays, unions and names', () => {
    expect(p('IF(A1,,2)')).toBe('IF(A1,_,2)');
    expect(p('NOW()')).toBe('NOW()');
    expect(p('{1,2;3,-4}')).toBe('[[1,2],[3,-4]]');
    expect(p('{"a",TRUE}')).toBe('[["a",true]]');
    expect(p('SUM((A1,B2))')).toBe('SUM(U(A1,B2))');
    expect(p('MyName*2')).toBe('(MyName*2)');
    expect(p('_xlfn.CONCAT("a")')).toBe('CONCAT("a")');
    expect(p("SUM('My Sheet'!A1:B2)")).toBe("SUM('My Sheet'!A1:B2)");
  });
  it('throws syntax errors', () => {
    for (const bad of ['1+', 'SUM(1', '(1', '{1,2;3}', '"abc', '1 2', ')']) {
      expect(() => parseFormula(bad), bad).toThrow(FormulaSyntaxError);
    }
  });
});
