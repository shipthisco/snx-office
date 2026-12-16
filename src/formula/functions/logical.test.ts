import { afterEach, describe, expect, it } from 'vitest';
import { TestWorkbook } from '../test-host';
import { EvalContext } from '../evaluator';
import type { Scalar } from '../types';
import { ERR } from '../values';
import { compileCriteria } from './logical';

function wb(cells: Record<string, Scalar> = {}): TestWorkbook {
  const w = new TestWorkbook();
  w.set(cells);
  w.engine.rebuild();
  return w;
}

describe('criteria', () => {
  const t = (crit: Scalar, v: Scalar): boolean => compileCriteria(crit)(v);
  it('numbers and comparisons', () => {
    expect(t(5, 5)).toBe(true);
    expect(t(5, '5')).toBe(true);
    expect(t('>5', 6)).toBe(true);
    expect(t('>5', 5)).toBe(false);
    expect(t('>5', '6')).toBe(false); // ordering ignores text
    expect(t('>=5', 5)).toBe(true);
    expect(t('<5', null)).toBe(false);
    expect(t('<>5', 'x')).toBe(true);
    expect(t('<>5', null)).toBe(true);
    expect(t('<>5', 5)).toBe(false);
    expect(t('=0.3', 0.1 + 0.2)).toBe(true);
    expect(t(null, 0)).toBe(true); // empty criteria cell means 0
  });
  it('text, wildcards and escapes', () => {
    expect(t('apple', 'APPLE')).toBe(true);
    expect(t('ap*', 'Apricot')).toBe(true);
    expect(t('ab*', 'Apricot')).toBe(false);
    expect(t('ap*', 'apple pie')).toBe(true);
    expect(t('a?c', 'abc')).toBe(true);
    expect(t('a?c', 'abbc')).toBe(false);
    expect(t('~*', '*')).toBe(true);
    expect(t('~*', 'x')).toBe(false);
    expect(t('what~?', 'what?')).toBe(true);
    expect(t('a.b', 'axb')).toBe(false);
    expect(t('<>a*', 'abc')).toBe(false);
    expect(t('<>a*', 5)).toBe(true);
    expect(t('>b', 'c')).toBe(true);
    expect(t('>b', 5)).toBe(false);
  });
  it('blanks, booleans and errors', () => {
    expect(t('', null)).toBe(true);
    expect(t('', '')).toBe(true);
    expect(t('=', null)).toBe(true);
    expect(t('=', '')).toBe(false);
    expect(t('<>', '')).toBe(true);
    expect(t('<>', null)).toBe(false);
    expect(t(true, true)).toBe(true);
    expect(t(true, 1)).toBe(false);
    expect(t('FALSE', false)).toBe(true);
    expect(t('#N/A', ERR.NA)).toBe(true);
    expect(t('<>#N/A', ERR.NA)).toBe(false);
    expect(t('>1', ERR.NA)).toBe(false);
  });
  it('dates in criteria', () => {
    expect(t('>1/1/2020', 43900)).toBe(true);
    expect(t('>1/1/2020', 43800)).toBe(false);
  });
});

describe('XOR', () => {
  const w = wb({ A1: true, A2: true, A3: 'x', A4: 1 });
  it.each([
    ['XOR(TRUE,FALSE)', true],
    ['XOR(TRUE,TRUE)', false],
    ['XOR(A1:A4)', true],
    ['XOR(A1:A2)', false],
    ['XOR({1,0,1,1})', true],
    ['XOR(A3)', '#VALUE!'],
    ['XOR("x")', '#VALUE!'],
    ['XOR(1/0,TRUE)', '#DIV/0!'],
  ])('%s = %s', (f, v) => expect(w.calc(f)).toBe(v));
});

describe('IFNA', () => {
  const w = wb({ A1: '=NA()', A2: 5, A3: '=1/0' });
  it('replaces only #N/A', () => {
    expect(w.calc('IFNA(A1,"none")')).toBe('none');
    expect(w.calc('IFNA(A2,"none")')).toBe(5);
    expect(w.calc('IFNA(A3,"none")')).toBe('#DIV/0!');
    expect(w.calc('IFNA(NA(),A2*2)')).toBe(10);
  });
  it('works element-wise on arrays', () => {
    expect(w.calc('SUM(IFNA(A1:A2,100))')).toBe(105);
  });
  it('does not evaluate the fallback when not needed', () => {
    expect(w.calc('IFNA(1,NA())')).toBe(1);
  });
});

describe('IFS', () => {
  const w = wb({ A1: 85, A2: 0 });
  it.each([
    ['IFS(A1>=90,"A",A1>=80,"B",TRUE,"C")', 'B'],
    ['IFS(A1>=90,"A")', '#N/A'],
    ['IFS(A2=0,"zero",TRUE,1/A2)', 'zero'],
    ['IFS(A2<>0,1/A2,TRUE,"safe")', 'safe'],
    ['IFS("x",1)', '#VALUE!'],
    ['IFS(1/0,1)', '#DIV/0!'],
    ['IFS(TRUE)', '#VALUE!'],
  ])('%s = %s', (f, v) => expect(w.calc(f)).toBe(v));
  it('handles array conditions element-wise', () => {
    expect(w.calc('IFS({1,0,0}=1,"one",{1,0,0}=0,"zero")')).toEqual([['one', 'zero', 'zero']]);
    expect(w.calc('IFS({1,2}>5,"big")')).toEqual([['#N/A', '#N/A']]);
  });
  it('returns a reference so outer functions can use it', () => {
    const w2 = wb({ A1: 1, A2: 2, A3: 3 });
    expect(w2.calc('SUM(IFS(TRUE,A1:A3))')).toBe(6);
  });
});

describe('SWITCH', () => {
  const w = wb({ A1: 2, A2: 'b' });
  it.each([
    ['SWITCH(A1,1,"one",2,"two","other")', 'two'],
    ['SWITCH(A1,1,"one",3,"three","other")', 'other'],
    ['SWITCH(A1,1,"one",3,"three")', '#N/A'],
    ['SWITCH(A2,"B","bee")', 'bee'],
    ['SWITCH(1/0,1,"x")', '#DIV/0!'],
    ['SWITCH(3,1,"x",3,A1*10)', 20],
  ])('%s = %s', (f, v) => expect(w.calc(f)).toBe(v));
  it('only evaluates the chosen result', () => {
    expect(w.calc('SWITCH(1,1,"ok",2,NA())')).toBe('ok');
  });
  it('maps an array expression', () => {
    expect(w.calc('SWITCH({1,2,3},1,"a",2,"b","z")')).toEqual([['a', 'b', 'z']]);
  });
});

describe('core logical functions still behave with the library loaded', () => {
  const w = wb({ A1: 3 });
  it.each([
    ['IF(A1>2,"big","small")', 'big'],
    ['AND(TRUE,A1>1)', true],
    ['OR(FALSE,A1>5)', false],
    ['NOT(A1)', false],
    ['IFERROR(1/0,"div")', 'div'],
    ['TRUE()', true],
    ['FALSE()', false],
  ])('%s = %s', (f, v) => expect(w.calc(f)).toBe(v));
});

// ---- epoch-gated range snapshots (the engine must expose `epoch`; simulated here) ---------------------------------

describe('range snapshot cache with an epoch-aware context', () => {
  let epoch = 0;
  const proto = EvalContext.prototype as unknown as Record<string, unknown>;
  const install = (): void => {
    Object.defineProperty(proto, 'epoch', { configurable: true, get: () => epoch });
  };
  afterEach(() => {
    delete proto.epoch;
  });
  /** What the engine is expected to do: a new epoch per public engine call that may observe changed cells. */
  const edit = (w: TestWorkbook, ref: string, v: Scalar): void => {
    epoch++;
    w.edit(ref, v);
  };

  it('gives the same results as uncached scans and stays correct across edits', () => {
    const cells: Record<string, Scalar> = {};
    for (let r = 1; r <= 2000; r++) {
      cells[`A${r}`] = r % 7 === 0 ? 'Seven' : r % 5 === 0 ? String(r % 3) : r % 3;
      cells[`B${r}`] = r;
    }
    const formulas: Record<string, Scalar> = {
      D1: '=COUNTIF($A$1:$A$2000,0)',
      D2: '=COUNTIF($A$1:$A$2000,"seven")',
      D3: '=SUMIF($A$1:$A$2000,1,$B$1:$B$2000)',
      D4: '=COUNTIFS($A$1:$A$2000,2,$B$1:$B$2000,">1000")',
      D5: '=AVERAGEIF($A$1:$A$2000,"Seven",$B$1:$B$2000)',
      D6: '=MAXIFS($B$1:$B$2000,$A$1:$A$2000,"1")',
      D7: '=COUNTIF($A$1:$A$2000,">0")',
      D8: '=COUNTIF($A$1:$A$2000,"S*")',
    };
    const plain = wb({ ...cells, ...formulas });
    const expected = Object.keys(formulas).map((k) => plain.get(k));
    install();
    epoch++;
    const cached = wb({ ...cells, ...formulas });
    expect(Object.keys(formulas).map((k) => cached.get(k))).toEqual(expected);
    // Edit inside the range: results must follow.
    edit(cached, 'A7', 0);
    edit(plain, 'A7', 0);
    expect(Object.keys(formulas).map((k) => cached.get(k))).toEqual(Object.keys(formulas).map((k) => plain.get(k)));
  });

  it('answers 5,000 filled-down COUNTIFs over 20k rows from one index', () => {
    install();
    epoch++;
    const w = new TestWorkbook();
    for (let r = 1; r <= 20000; r++) w.set(`A${r}`, `k${r % 1000}`);
    for (let r = 1; r <= 5000; r++) {
      w.set(`B${r}`, `k${r % 1000}`);
      w.set(`C${r}`, `=COUNTIF($A$1:$A$20000,B${r})`);
    }
    const t0 = performance.now();
    w.engine.rebuild();
    const dt = performance.now() - t0;
    expect(w.get('C1')).toBe(20);
    expect(w.get('C5000')).toBe(20);
    expect(dt).toBeLessThan(1000);
    edit(w, 'A1', 'k0');
    expect(w.get('C1')).toBe(19);
    expect(w.get('C1000')).toBe(21);
  });
});

describe('criteria match error values', () => {
  it('compileCriteria handles error criteria', () => {
    expect(compileCriteria(ERR.NA)(ERR.NA)).toBe(true);
    expect(compileCriteria(ERR.NA)(ERR.VALUE)).toBe(false);
  });
});
