import { describe, expect, it } from 'vitest';
import { fixture } from './testUtil';
import { readXlsx } from './reader';
import { writeXlsx } from './writer';

const big = (): Uint8Array => fixture('big.xlsx');

describe('performance: fixtures/big.xlsx (100k rows x 10 cols)', () => {
  it('reads in < 4 s and holds every cell', () => {
    const bytes = big();
    const t0 = performance.now();
    const wb = readXlsx(bytes);
    const ms = performance.now() - t0;
    const s = wb.getSheet(0)!;
    console.log(`[perf] read big.xlsx: ${ms.toFixed(0)} ms, rows=${s.cells.maxRow + 1}, cols=${s.cells.maxCol + 1}`);
    expect(ms).toBeLessThan(4000);
    expect(s.cells.maxRow + 1).toBeGreaterThanOrEqual(100000);
    expect(s.getValue(0, 0)).toBe('Col0');
    expect(s.getValue(2, 1)).toBe(2);
    expect(s.getValue(2, 2)).toBe('text 1');
    expect(s.getValue(1, 7)).toBe(true);
    expect(s.getFormula(1, 5)).toBe('A2+B2');
    let count = 0;
    s.cells.forEachInColumn(0, 0, 1 << 20, () => count++);
    expect(count).toBe(s.cells.maxRow + 1);
  });

  it('column scan (SUM over 100k cells) is fast', () => {
    const wb = readXlsx(big());
    const s = wb.getSheet(0)!;
    const t0 = performance.now();
    let sum = 0;
    s.cells.forEachInColumn(0, 1, 1 << 20, (_r, b, i) => {
      if (b.t[i] === 2) sum += b.n[i]!;
    });
    const ms = performance.now() - t0;
    console.log(`[perf] column scan: ${ms.toFixed(1)} ms, sum=${sum}`);
    expect(ms).toBeLessThan(100);
  });

  it('writes an edited 1M-cell sheet in < 4 s', () => {
    const wb = readXlsx(big());
    const s = wb.getSheet(0)!;
    s.setValue(5, 5, 'edited');
    const t0 = performance.now();
    const out = writeXlsx(wb);
    const ms = performance.now() - t0;
    console.log(`[perf] write big.xlsx: ${ms.toFixed(0)} ms, ${(out.length / 1e6).toFixed(1)} MB`);
    expect(ms).toBeLessThan(4000);
    const back = readXlsx(out);
    expect(back.getSheet(0)!.getValue(5, 5)).toBe('edited');
    expect(back.getSheet(0)!.getValue(99999, 0)).toBe(s.getValue(99999, 0));
  });
});
