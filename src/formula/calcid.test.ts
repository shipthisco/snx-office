import { describe, expect, it } from 'vitest';
import { TestWorkbook } from './test-host';

// The engine exposes a per-pass id (ctx.calcId / ctx.epoch) so lookup and criteria functions can share one
// index per range per pass. These tests check results stay correct across edits and that scale is reasonable.
describe('engine calcId (per-pass function caches)', () => {
  it('increments on every public entry point', () => {
    const wb = new TestWorkbook();
    wb.set('A1', 1);
    const e = wb.engine;
    const seen = new Set<number>([e.calcId]);
    e.rebuild();
    seen.add(e.calcId);
    e.recalc();
    seen.add(e.calcId);
    // A second engine never reuses an id of the first (function caches are module-level).
    const other = new TestWorkbook().engine;
    other.recalc();
    seen.add(other.calcId);
    e.evaluate('A1', { sheet: 'Sheet1', row: 0, col: 0 });
    seen.add(e.calcId);
    expect(seen.size).toBe(5);
  });

  it('exact VLOOKUP / COUNTIF fill-downs are fast and stay correct after edits', () => {
    const N = 5000;
    const wb = new TestWorkbook();
    const cells: Record<string, string | number> = {};
    for (let i = 1; i <= N; i++) {
      cells[`A${i}`] = `k${i}`;
      cells[`B${i}`] = i * 10;
      cells[`C${i}`] = `=VLOOKUP("k${N + 1 - i}",$A$1:$B$${N},2,FALSE)`;
      cells[`D${i}`] = `=COUNTIF($B$1:$B$${N},B${i})`;
    }
    wb.set(cells);
    const t0 = performance.now();
    wb.engine.rebuild();
    const ms = performance.now() - t0;
    expect(wb.get('C1')).toBe(N * 10);
    expect(wb.get(`C${N}`)).toBe(10);
    expect(wb.get('D7')).toBe(1);
    // Without the per-pass index this is ~N*N/2 reads (seconds); with it, well under a second.
    expect(ms).toBeLessThan(1500);
    // Edit a table value: every lookup recalculates and must see the new value, not a stale index.
    wb.edit(`B${N}`, 70);
    expect(wb.get('C1')).toBe(70);
    expect(wb.get('D7')).toBe(2);
    expect(wb.get(`D${N}`)).toBe(2);
    wb.edit(`A${N}`, 'zzz');
    expect(wb.get('C1')).toBe('#N/A');
  });
});
