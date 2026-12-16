import { describe, expect, it } from 'vitest';
import { TestHost } from './test-host';
import { FormulaEngine } from './engine';

// ~250 ms when run alone; the limit is generous because `vitest run` executes ~50 files in parallel and CPU
// contention made a 1.5 s limit flaky. It still catches an order-of-magnitude regression.
const BUILD_LIMIT_MS = 2500;

describe('performance', () => {
  it('rebuilds 100k formulas (=A+B) in < 2.5 s and recalcs one edit incrementally', () => {
    const host = new TestHost();
    const N = 100000;
    for (let r = 0; r < N; r++) {
      host.setRaw({ sheet: 'Sheet1', row: r, col: 0 }, r);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, 1);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 2 }, `=A${r + 1}+B${r + 1}`);
    }
    host.setRaw({ sheet: 'Sheet1', row: 0, col: 4 }, '=SUM(C1:C100000)');
    const engine = new FormulaEngine(host);
    const t0 = performance.now();
    engine.rebuild();
    const buildMs = performance.now() - t0;
    expect(host.getValue({ sheet: 'Sheet1', row: N - 1, col: 2 })).toBe(N);
    expect(host.getValue({ sheet: 'Sheet1', row: 0, col: 4 })).toBe((N * (N - 1)) / 2 + N);

    host.computeCount = 0;
    host.setRaw({ sheet: 'Sheet1', row: 500, col: 0 }, 1000);
    const t1 = performance.now();
    const changed = engine.setCell({ sheet: 'Sheet1', row: 500, col: 0 });
    const editMs = performance.now() - t1;
    expect(changed.length).toBe(2);
    expect(host.computeCount).toBe(2);
    console.log(`rebuild 100k: ${buildMs.toFixed(0)} ms, single edit: ${editMs.toFixed(2)} ms`);
    expect(buildMs).toBeLessThan(BUILD_LIMIT_MS);
    expect(editMs).toBeLessThan(50);
  });

  it('edits under many overlapping ranges stay fast (running totals)', () => {
    const host = new TestHost();
    const N = 5000;
    for (let r = 0; r < N; r++) {
      host.setRaw({ sheet: 'Sheet1', row: r, col: 0 }, 1);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, `=SUM($A$1:A${r + 1})`);
    }
    const engine = new FormulaEngine(host);
    engine.rebuild();
    expect(host.getValue({ sheet: 'Sheet1', row: N - 1, col: 1 })).toBe(N);
    host.setRaw({ sheet: 'Sheet1', row: N - 1, col: 0 }, 2);
    const t = performance.now();
    const changed = engine.setCell({ sheet: 'Sheet1', row: N - 1, col: 0 });
    const ms = performance.now() - t;
    expect(changed.length).toBe(1);
    expect(ms).toBeLessThan(50);
  });
});

describe('performance: mixed formula shapes', () => {
  it('rebuilds 100k formulas with small ranges, absolute refs and IF in < 2.5 s', () => {
    const host = new TestHost();
    const N = 100000;
    host.setRaw({ sheet: 'Sheet1', row: 0, col: 6 }, 2);
    for (let r = 0; r < N; r++) {
      host.setRaw({ sheet: 'Sheet1', row: r, col: 0 }, r % 7);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, 3);
      const f = r % 3 === 0 ? `=SUM(A${r + 1}:B${r + 1})` : r % 3 === 1 ? `=A${r + 1}*$G$1` : `=IF(A${r + 1}>3,B${r + 1},0)`;
      host.setRaw({ sheet: 'Sheet1', row: r, col: 2 }, f);
    }
    const engine = new FormulaEngine(host);
    const t0 = performance.now();
    engine.rebuild();
    const ms = performance.now() - t0;
    expect(host.getValue({ sheet: 'Sheet1', row: 3, col: 2 })).toBe(6); // SUM(A4:B4) = 3+3
    host.computeCount = 0;
    host.setRaw({ sheet: 'Sheet1', row: 0, col: 6 }, 5);
    const t1 = performance.now();
    engine.setCell({ sheet: 'Sheet1', row: 0, col: 6 });
    const editMs = performance.now() - t1;
    expect(host.computeCount).toBe(33333);
    console.log(`mixed rebuild 100k: ${ms.toFixed(0)} ms; edit hitting 33k dependents: ${editMs.toFixed(0)} ms`);
    expect(ms).toBeLessThan(BUILD_LIMIT_MS);
  });
});

describe('performance: structural edits', () => {
  it('inserting a row with 100k formulas rewrites and re-keys in < 2.5 s', () => {
    const host = new TestHost();
    const N = 100000;
    for (let r = 0; r < N; r++) {
      host.setRaw({ sheet: 'Sheet1', row: r, col: 0 }, r);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, `=A${r + 1}*2`);
    }
    const engine = new FormulaEngine(host);
    engine.rebuild();
    const t0 = performance.now();
    const edits = engine.shift('Sheet1', 'row', 50000, 1);
    const ms = performance.now() - t0;
    expect(edits.length).toBe(50000);
    expect(edits[edits.length - 1].formula).toBe(`A${N + 1}*2`);
    console.log(`shift with 100k formulas: ${ms.toFixed(0)} ms`);
    expect(ms).toBeLessThan(BUILD_LIMIT_MS);
  });
});

describe('performance: shared big ranges (aggregate cache)', () => {
  it('"% of total" over 20k rows: rebuild and one edit are linear, values exact', () => {
    const host = new TestHost();
    const N = 20000;
    for (let r = 0; r < N; r++) {
      host.setRaw({ sheet: 'Sheet1', row: r, col: 0 }, r + 1);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, `=A${r + 1}/SUM($A$1:$A$${N})`);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 2 }, `=AVERAGE($A$1:$A$${N})+MAX($A$1:$A$${N})+COUNT($A$1:$A$${N})+COUNTA($A$1:$A$${N})-MIN($A$1:$A$${N})`);
    }
    const engine = new FormulaEngine(host);
    const t0 = performance.now();
    engine.rebuild();
    const buildMs = performance.now() - t0;
    const total = (N * (N + 1)) / 2;
    expect(host.getValue({ sheet: 'Sheet1', row: 9, col: 1 })).toBe(10 / total);
    expect(host.getValue({ sheet: 'Sheet1', row: 0, col: 2 })).toBe(total / N + N + N + N - 1);
    host.setRaw({ sheet: 'Sheet1', row: 2, col: 0 }, 999);
    const t1 = performance.now();
    engine.setCell({ sheet: 'Sheet1', row: 2, col: 0 });
    const editMs = performance.now() - t1;
    const total2 = total - 3 + 999;
    expect(host.getValue({ sheet: 'Sheet1', row: 9, col: 1 })).toBe(10 / total2);
    console.log(`%-of-total 20k: rebuild ${buildMs.toFixed(0)} ms, edit ${editMs.toFixed(0)} ms`);
    expect(buildMs).toBeLessThan(BUILD_LIMIT_MS);
    expect(editMs).toBeLessThan(1000);
  });

  it('running totals SUM($A$1:A_i) over 20k rows are linear and exact', () => {
    const host = new TestHost();
    const N = 20000;
    for (let r = 0; r < N; r++) {
      host.setRaw({ sheet: 'Sheet1', row: r, col: 0 }, 0.1);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, `=SUM($A$1:A${r + 1})`);
    }
    const engine = new FormulaEngine(host);
    const t0 = performance.now();
    engine.rebuild();
    const buildMs = performance.now() - t0;
    let s = 0;
    for (let r = 0; r < 100; r++) s += 0.1;
    expect(host.getValue({ sheet: 'Sheet1', row: 99, col: 1 })).toBe(s); // bit-identical to a direct scan
    host.setRaw({ sheet: 'Sheet1', row: 0, col: 0 }, 5);
    const t1 = performance.now();
    engine.setCell({ sheet: 'Sheet1', row: 0, col: 0 });
    const editMs = performance.now() - t1;
    expect(host.getValue({ sheet: 'Sheet1', row: 0, col: 1 })).toBe(5);
    console.log(`running sum 20k: rebuild ${buildMs.toFixed(0)} ms, edit ${editMs.toFixed(0)} ms`);
    expect(buildMs).toBeLessThan(BUILD_LIMIT_MS);
    expect(editMs).toBeLessThan(1000);
  });

  it('cumulative column reading itself (B_i = SUM($B$1:B_{i-1})+1) stays correct', () => {
    const host = new TestHost();
    const N = 3000;
    host.setRaw({ sheet: 'Sheet1', row: 0, col: 1 }, 1);
    for (let r = 1; r < N; r++) host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, `=SUM($B$1:B${r})+1`);
    const engine = new FormulaEngine(host);
    engine.rebuild();
    // B1=1, B2=2, B3=4, B4=8 ... B_k = 2^(k-1)
    expect(host.getValue({ sheet: 'Sheet1', row: 10, col: 1 })).toBe(1024);
  });

  it('errors and blanks inside a cached range follow SUM/COUNT rules', () => {
    const host = new TestHost();
    for (let r = 0; r < 200; r++) host.setRaw({ sheet: 'Sheet1', row: r, col: 0 }, r === 150 ? '=1/0' : r % 2 ? 'x' : 1);
    for (let r = 0; r < 200; r++) host.setRaw({ sheet: 'Sheet1', row: r, col: 2 }, `=SUM($A$1:A${r + 1})`);
    host.setRaw({ sheet: 'Sheet1', row: 0, col: 3 }, '=COUNT($A$1:$A$200)');
    host.setRaw({ sheet: 'Sheet1', row: 1, col: 3 }, '=COUNT($A$1:$A$200)');
    host.setRaw({ sheet: 'Sheet1', row: 2, col: 3 }, '=COUNTA($A$1:$A$200)');
    const engine = new FormulaEngine(host);
    engine.rebuild();
    expect(host.getValue({ sheet: 'Sheet1', row: 149, col: 2 })).toBe(75);
    expect(String(host.getValue({ sheet: 'Sheet1', row: 150, col: 2 }))).toBe('#DIV/0!');
    expect(String(host.getValue({ sheet: 'Sheet1', row: 199, col: 2 }))).toBe('#DIV/0!');
    expect(host.getValue({ sheet: 'Sheet1', row: 1, col: 3 })).toBe(99);
    expect(host.getValue({ sheet: 'Sheet1', row: 2, col: 3 })).toBe(200);
  });
});

describe('performance: ranges over formula cells (range nodes in the graph)', () => {
  it('50k rows of D=B*C, K=D/SUM($D$1:$D$N), E=SUM($D$1:D_i) build in linear time', () => {
    const host = new TestHost();
    const N = 50000;
    for (let r = 0; r < N; r++) {
      host.setRaw({ sheet: 'Sheet1', row: r, col: 1 }, 2);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 2 }, 3);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 3 }, `=B${r + 1}*C${r + 1}`);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 4 }, `=SUM($D$1:D${r + 1})`);
      host.setRaw({ sheet: 'Sheet1', row: r, col: 10 }, `=D${r + 1}/SUM($D$1:$D$${N})`);
    }
    const engine = new FormulaEngine(host);
    const t0 = performance.now();
    engine.rebuild();
    const buildMs = performance.now() - t0;
    expect(host.getValue({ sheet: 'Sheet1', row: N - 1, col: 4 })).toBe(6 * N);
    expect(host.getValue({ sheet: 'Sheet1', row: 5, col: 10 })).toBe(1 / N);
    host.setRaw({ sheet: 'Sheet1', row: N - 1, col: 1 }, 4);
    const t1 = performance.now();
    const changed = engine.setCell({ sheet: 'Sheet1', row: N - 1, col: 1 });
    const editMs = performance.now() - t1;
    // D_N, E_N and all N of K changed
    expect(changed.length).toBe(N + 2);
    expect(host.getValue({ sheet: 'Sheet1', row: N - 1, col: 4 })).toBe(6 * N + 6);
    expect(engine.dependentsOf({ sheet: 'Sheet1', row: 0, col: 3 }).length).toBe(2 * N);
    console.log(`range nodes 150k formulas: rebuild ${buildMs.toFixed(0)} ms, edit ${editMs.toFixed(0)} ms`);
    expect(buildMs).toBeLessThan(BUILD_LIMIT_MS);
    expect(editMs).toBeLessThan(1500);
  });
});
