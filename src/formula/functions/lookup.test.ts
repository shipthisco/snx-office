import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { EvalContext } from '../evaluator';
import { TestWorkbook } from '../test-host';
import './index';

/*
 *     A        B      C     D
 * 1   Apple    10     x     1
 * 2   Banana   20     y     3
 * 3   Cherry   30     z     5
 * 4   apple2   40     w     7
 */
function wb(): TestWorkbook {
  const w = new TestWorkbook(['Sheet1', 'Data']);
  w.set({
    A1: 'Apple', B1: 10, C1: 'x', D1: 1,
    A2: 'Banana', B2: 20, C2: 'y', D2: 3,
    A3: 'Cherry', B3: 30, C3: 'z', D3: 5,
    A4: 'apple2', B4: 40, C4: 'w', D4: 7,
    F1: 'r1', G1: 'r2', H1: 'r3',
    F2: 100, G2: 200, H2: 300,
    'Data!A1': 'k', 'Data!B1': 'v',
  });
  w.engine.rebuild();
  return w;
}

describe('VLOOKUP / HLOOKUP / LOOKUP', () => {
  const w = wb();
  const c = (f: string) => w.calc(f);
  it('exact match, case-insensitive, wildcards', () => {
    expect(c('VLOOKUP("banana",A1:C4,2,FALSE)')).toBe(20);
    expect(c('VLOOKUP("cherry",A1:C4,3,0)')).toBe('z');
    expect(c('VLOOKUP("App*",A1:B4,2,FALSE)')).toBe(10);
    expect(c('VLOOKUP("?anana",A1:B4,2,FALSE)')).toBe(20);
    expect(c('VLOOKUP("nope",A1:B4,2,FALSE)')).toBe('#N/A');
    expect(c('VLOOKUP(20,B1:C4,2,FALSE)')).toBe('y');
    expect(c('VLOOKUP("20",B1:C4,2,FALSE)')).toBe('#N/A');
  });
  it('approximate match on sorted data', () => {
    expect(c('VLOOKUP(4,D1:D4,1)')).toBe(3);
    expect(c('VLOOKUP(4,D1:D4,1,TRUE)')).toBe(3);
    expect(c('VLOOKUP(100,D1:D4,1)')).toBe(7);
    expect(c('VLOOKUP(0,D1:D4,1)')).toBe('#N/A');
    expect(c('VLOOKUP(5,D1:D4,1)')).toBe(5);
  });
  it('validates the column index', () => {
    expect(c('VLOOKUP("Apple",A1:B4,3,FALSE)')).toBe('#REF!');
    expect(c('VLOOKUP("Apple",A1:B4,0,FALSE)')).toBe('#VALUE!');
  });
  it('works on whole columns and arrays', () => {
    expect(c('VLOOKUP("Cherry",A:D,4,FALSE)')).toBe(5);
    expect(c('VLOOKUP(2,{1,"a";2,"b";3,"c"},2,FALSE)')).toBe('b');
  });
  it('HLOOKUP', () => {
    expect(c('HLOOKUP("r2",F1:H2,2,FALSE)')).toBe(200);
    expect(c('HLOOKUP("r9",F1:H2,2,FALSE)')).toBe('#N/A');
    expect(c('HLOOKUP(3,{1,2,3;"a","b","c"},2)')).toBe('c');
  });
  it('LOOKUP vector and array forms', () => {
    expect(c('LOOKUP(4,D1:D4,C1:C4)')).toBe('y');
    expect(c('LOOKUP(6,D1:D4)')).toBe(5);
    expect(c('LOOKUP(2,{1,2,3;"a","b","c"})')).toBe('b');
  });
});

describe('MATCH / XMATCH / XLOOKUP', () => {
  const w = wb();
  const c = (f: string) => w.calc(f);
  it('MATCH types', () => {
    expect(c('MATCH("cherry",A1:A4,0)')).toBe(3);
    expect(c('MATCH(4,D1:D4)')).toBe(2);
    expect(c('MATCH(4,D1:D4,1)')).toBe(2);
    expect(c('MATCH(4,{7,5,3,1},-1)')).toBe(2);
    expect(c('MATCH(9,{7,5,3,1},-1)')).toBe('#N/A');
    expect(c('MATCH("b*",A1:A4,0)')).toBe(2);
    expect(c('MATCH("r3",F1:H1,0)')).toBe(3);
    expect(c('MATCH(1,A1:B4,0)')).toBe('#N/A');
  });
  it('XMATCH modes', () => {
    expect(c('XMATCH(5,D1:D4)')).toBe(3);
    expect(c('XMATCH(4,D1:D4,-1)')).toBe(2);
    expect(c('XMATCH(4,D1:D4,1)')).toBe(3);
    expect(c('XMATCH("*e*",A1:A4,2)')).toBe(1);
    expect(c('XMATCH("*e*",A1:A4,2,-1)')).toBe(4);
    expect(c('XMATCH(5,D1:D4,0,2)')).toBe(3);
    expect(c('XMATCH(6,D1:D4,1,2)')).toBe(4);
    expect(c('XMATCH(6,D1:D4,-1,2)')).toBe(3);
    expect(c('XMATCH(6,{7,5,3,1},-1,-2)')).toBe(2);
    expect(c('XMATCH(6,{7,5,3,1},1,-2)')).toBe(1);
  });
  it('XLOOKUP returns values, rows and defaults', () => {
    expect(c('XLOOKUP("banana",A1:A4,B1:B4)')).toBe(20);
    expect(c('XLOOKUP("zzz",A1:A4,B1:B4,"none")')).toBe('none');
    expect(c('XLOOKUP("zzz",A1:A4,B1:B4)')).toBe('#N/A');
    expect(c('XLOOKUP(4,D1:D4,C1:C4,,1)')).toBe('z');
    expect(c('XLOOKUP(4,D1:D4,C1:C4,,-1)')).toBe('y');
    expect(c('XLOOKUP("Banana",A1:A4,B1:D4)')).toEqual([[20, 'y', 3]]);
    expect(c('XLOOKUP("r2",F1:H1,F2:H2)')).toBe(200);
    expect(c('XLOOKUP("a",A1:A4,B1:B3)')).toBe('#VALUE!');
    expect(c('SUM(XLOOKUP("Banana",A1:A4,B1:B4):B4)')).toBe(90);
  });
});

describe('INDEX / CHOOSE / ROW / COLUMN / ADDRESS / OFFSET / INDIRECT', () => {
  const w = wb();
  const c = (f: string, at?: string) => w.calc(f, at);
  it('INDEX', () => {
    expect(c('INDEX(A1:D4,2,3)')).toBe('y');
    expect(c('INDEX(B1:B4,3)')).toBe(30);
    expect(c('INDEX(F1:H1,2)')).toBe('r2');
    expect(c('SUM(INDEX(B1:D4,0,1))')).toBe(100);
    expect(c('SUM(INDEX(B1:D4,2,0))')).toBe(20 + 3);
    expect(c('INDEX(A1:D4,5,1)')).toBe('#REF!');
    expect(c('INDEX({1,2;3,4},2,1)')).toBe(3);
    expect(c('INDEX({1,2;3,4},0,2)')).toEqual([[2], [4]]);
    expect(c('SUM(B1:INDEX(B1:B4,3))')).toBe(60);
    expect(c('INDEX(A1:B2,1,1,2)')).toBe('#REF!');
    expect(c('INDEX(B1:B4,MATCH("Cherry",A1:A4,0))')).toBe(30);
  });
  it('CHOOSE', () => {
    expect(c('CHOOSE(2,"a","b","c")')).toBe('b');
    expect(c('CHOOSE(4,"a","b","c")')).toBe('#VALUE!');
    expect(c('SUM(CHOOSE(1,B1:B4,D1:D4))')).toBe(100);
    expect(c('CHOOSE({1,2},"a","b")')).toEqual([['a', 'b']]);
    expect(c('CHOOSE(1,"a",1/0)')).toBe('a');
  });
  it('ROW / COLUMN / ROWS / COLUMNS', () => {
    expect(c('ROW()', 'Sheet1!E7')).toBe(7);
    expect(c('COLUMN()', 'Sheet1!E7')).toBe(5);
    expect(c('ROW(C3)')).toBe(3);
    expect(c('COLUMN(C3:E3)')).toBe(3);
    expect(c('SUMPRODUCT(ROW(A1:A3))')).toBe(6);
    expect(c('ROWS(A1:D4)')).toBe(4);
    expect(c('COLUMNS(A1:D4)')).toBe(4);
    expect(c('ROWS({1,2;3,4;5,6})')).toBe(3);
    expect(c('COLUMNS(A:C)')).toBe(3);
    expect(c('ROW(5)')).toBe('#VALUE!');
  });
  it('ADDRESS', () => {
    expect(c('ADDRESS(2,3)')).toBe('$C$2');
    expect(c('ADDRESS(2,3,2)')).toBe('C$2');
    expect(c('ADDRESS(2,3,3)')).toBe('$C2');
    expect(c('ADDRESS(2,3,4)')).toBe('C2');
    expect(c('ADDRESS(2,3,1,FALSE)')).toBe('R2C3');
    expect(c('ADDRESS(2,3,4,FALSE)')).toBe('R[2]C[3]');
    expect(c('ADDRESS(1,1,1,TRUE,"My Sheet")')).toBe("'My Sheet'!$A$1");
    expect(c('ADDRESS(0,1)')).toBe('#VALUE!');
    expect(c('ADDRESS(1,28)')).toBe('$AB$1');
  });
  it('OFFSET and INDIRECT', () => {
    expect(c('OFFSET(A1,1,1)')).toBe(20);
    expect(c('SUM(OFFSET(B1,0,0,3,1))')).toBe(60);
    expect(c('INDIRECT("B"&2)')).toBe(20);
    expect(c('SUM(INDIRECT("B1:B4"))')).toBe(100);
    expect(c('INDIRECT("Data!B1")')).toBe('v');
    expect(c('INDIRECT("nope!!")')).toBe('#REF!');
  });
});

describe('dynamic-array functions', () => {
  const w = wb();
  const c = (f: string) => w.calc(f);
  it('TRANSPOSE', () => {
    expect(c('TRANSPOSE({1,2,3})')).toEqual([[1], [2], [3]]);
    expect(c('TRANSPOSE(F1:H2)')).toEqual([
      ['r1', 100],
      ['r2', 200],
      ['r3', 300],
    ]);
  });
  it('UNIQUE', () => {
    expect(c('UNIQUE({1;2;1;3;2})')).toEqual([[1], [2], [3]]);
    expect(c('UNIQUE({1;2;1;3;2},FALSE,TRUE)')).toEqual([[3]]);
    expect(c('UNIQUE({"a";"A";"b"})')).toEqual([['a'], ['b']]);
    expect(c('UNIQUE({1,1,2},TRUE)')).toEqual([[1, 2]]);
    expect(c('UNIQUE({1;1},FALSE,TRUE)')).toBe('#CALC!');
  });
  it('SORT / SORTBY', () => {
    expect(c('SORT({3;1;2})')).toEqual([[1], [2], [3]]);
    expect(c('SORT({3;1;2},1,-1)')).toEqual([[3], [2], [1]]);
    expect(c('SORT({"b",2;"a",3;"c",1},2)')).toEqual([
      ['c', 1],
      ['b', 2],
      ['a', 3],
    ]);
    expect(c('SORT({3,1,2},1,1,TRUE)')).toEqual([[1, 2, 3]]);
    expect(c('SORT({1;"a";TRUE;2})')).toEqual([[1], [2], ['a'], [true]]);
    expect(c('SORT({1;2},3)')).toBe('#VALUE!');
    expect(c('SORTBY(A1:A3,B1:B3,-1)')).toEqual([['Cherry'], ['Banana'], ['Apple']]);
  });
  it('FILTER', () => {
    expect(c('FILTER(A1:B4,B1:B4>15)')).toEqual([
      ['Banana', 20],
      ['Cherry', 30],
      ['apple2', 40],
    ]);
    expect(c('FILTER(F1:H2,F2:H2<>200)')).toEqual([
      ['r1', 'r3'],
      [100, 300],
    ]);
    expect(c('FILTER(A1:A4,B1:B4>100)')).toBe('#CALC!');
    expect(c('FILTER(A1:A4,B1:B4>100,"none")')).toBe('none');
    expect(c('FILTER(A1:A4,B1:B2>1)')).toBe('#VALUE!');
  });
});

describe('lookup recalculation and performance', () => {
  it('recalculates when the table changes', () => {
    const w = wb();
    w.set('E1', '=VLOOKUP("Banana",A1:B4,2,FALSE)');
    w.engine.rebuild();
    expect(w.get('E1')).toBe(20);
    w.edit('B2', 99);
    expect(w.get('E1')).toBe(99);
    w.edit('A2', 'Kiwi');
    expect(w.get('E1')).toBe('#N/A');
  });
  it('20k exact lookups into a 20k-row table stay fast', () => {
    const w = new TestWorkbook();
    const n = 20000;
    const cells: Record<string, string | number> = {};
    for (let i = 1; i <= n; i++) {
      cells['A' + i] = i * 2;
      cells['B' + i] = 'v' + i;
    }
    // sorted keys: approximate lookups are O(log n)
    for (let i = 1; i <= n; i++) cells['C' + i] = `=VLOOKUP(${i * 2 + 1},$A$1:$B$${n},2,TRUE)`;
    // a few hundred exact lookups that hit late rows
    for (let i = 1; i <= 300; i++) cells['D' + i] = `=MATCH(${(n - i) * 2},$A$1:$A$${n},0)`;
    w.set(cells);
    const t0 = performance.now();
    w.engine.rebuild();
    const ms = performance.now() - t0;
    expect(w.get('C10')).toBe('v10');
    expect(w.get('D1')).toBe(n - 1);
    expect(ms).toBeLessThan(3000);
  });
});

describe('per-pass exact-match index (engine exposes ctx.calcId)', () => {
  // Simulate the requested engine feature: a calcId that changes on every engine entry point.
  let pass = 0;
  beforeAll(() => {
    Object.defineProperty(EvalContext.prototype, 'calcId', { get: () => pass, configurable: true });
  });
  afterAll(() => {
    delete (EvalContext.prototype as unknown as Record<string, unknown>).calcId;
  });
  function withPasses(w: TestWorkbook): TestWorkbook {
    const e = w.engine;
    const rebuild = e.rebuild.bind(e);
    const setCell = e.setCell.bind(e);
    const evaluate = e.evaluate.bind(e);
    e.rebuild = (o) => {
      pass++;
      return rebuild(o);
    };
    e.setCell = (a) => {
      pass++;
      return setCell(a);
    };
    e.evaluate = (f, at) => {
      pass++;
      return evaluate(f, at);
    };
    return w;
  }

  it('gives the same answers as scanning and never serves stale values', () => {
    const w = withPasses(new TestWorkbook());
    const n = 500;
    const cells: Record<string, string | number> = {};
    for (let i = 1; i <= n; i++) {
      cells['A' + i] = i % 3 === 0 ? 'k' + i : i;
      cells['B' + i] = i;
    }
    cells.A7 = 0.1 + 0.2;
    cells.D1 = '=VLOOKUP("K9",A1:B500,2,FALSE)';
    cells.D2 = '=MATCH(250,A1:A500,0)';
    cells.D3 = '=XLOOKUP(0.3,A1:A500,B1:B500)';
    cells.D4 = '=VLOOKUP("nope",A1:B500,2,FALSE)';
    cells.D5 = '=XMATCH(9,A1:A500,0,-1)';
    w.set(cells);
    w.engine.rebuild();
    expect([w.get('D1'), w.get('D2'), w.get('D3'), w.get('D4'), w.get('D5')]).toEqual([9, 250, 7, '#N/A', '#N/A']);
    // edits in the same synchronous task must invalidate the index
    w.edit('A2', 'k9');
    expect(w.get('D1')).toBe(2);
    w.edit('A2', 250);
    expect(w.get('D2')).toBe(2);
    w.edit('A2', 'nope');
    expect(w.get('D4')).toBe(2);
    expect(w.calc('MATCH("k300",A1:A500,0)')).toBe(300);
  });

  it('makes 10k exact VLOOKUPs into a 10k-row table fast', () => {
    const w = withPasses(new TestWorkbook());
    const n = 10000;
    const cells: Record<string, string | number> = {};
    for (let i = 1; i <= n; i++) {
      cells['A' + i] = 'k' + ((i * 7919) % n);
      cells['B' + i] = i;
      cells['C' + i] = `=VLOOKUP("k${i % n}",$A$1:$B$${n},2,FALSE)`;
    }
    w.set(cells);
    let t0 = performance.now();
    w.engine.rebuild();
    const rebuildMs = performance.now() - t0;
    t0 = performance.now();
    w.edit('A1', 'k1');
    const editMs = performance.now() - t0;
    expect(w.get('C1')).toBe(1);
    expect(rebuildMs).toBeLessThan(1000);
    expect(editMs).toBeLessThan(500);
  });
});
