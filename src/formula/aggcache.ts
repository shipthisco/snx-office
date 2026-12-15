/**
 * Per-calculation-pass cache of range aggregates (sum / count / count-non-blank / min / max / first error).
 *
 * Spreadsheets very often repeat the same big range in thousands of formulas:
 *   - "% of total":    B_i = A_i / SUM($A$1:$A$N)        (same range N times)
 *   - running totals:  B_i = SUM($A$1:A_i)               (ranges sharing their top-left corner)
 * Scanning the range for every formula makes these O(n^2). Here each distinct (sheet, top row, column span)
 * owns one cumulative entry that is extended row by row on demand, so every query is O(1) amortised and
 * the whole family costs O(n) per pass.
 *
 * Validity: entries live for one calculation pass (engine `calcId`). Reading a cell through the engine
 * computes pending formulas first, so once a row has been accumulated its values are final for the pass.
 * The only exception is a circular reference (a cell read while it is itself being evaluated); the engine
 * reports that through `circHit`, and the affected entry is dropped so callers fall back to a plain scan.
 *
 * Accumulation order equals the plain row-major scan, so sums are bit-for-bit identical to a direct SUM.
 */
import { FormulaError, type Scalar } from './types';

export interface RangeStats {
  /** Sum of the numbers. */
  sum: number;
  /** Count of numbers. */
  count: number;
  /** Count of non-blank cells (COUNTA). */
  countA: number;
  /** Min / max of the numbers (+Infinity / -Infinity when none). */
  min: number;
  max: number;
  /** First error in row-major order, or null. */
  error: FormulaError | null;
}

/** Ranges smaller than this are scanned directly (no bookkeeping). */
const MIN_CELLS = 64;

interface Entry {
  sheet: string;
  r1: number;
  c1: number;
  c2: number;
  /** Rows accumulated so far (rows r1 .. r1+n-1). */
  n: number;
  sum: Float64Array;
  count: Float64Array;
  countA: Float64Array;
  min: Float64Array;
  max: Float64Array;
  /** Row offset of the first row containing an error, or -1. */
  errAt: number;
  errVal: FormulaError | null;
}

export interface CellReader {
  read(sheet: string, row: number, col: number): Scalar;
  /** Set by the reader when a read hit a circular reference since the last reset. */
  circHit: boolean;
}

function grow(a: Float64Array, need: number): Float64Array {
  if (need <= a.length) return a;
  const b = new Float64Array(Math.max(need, a.length * 2));
  b.set(a);
  return b;
}

export class AggregateCache {
  private pass = -1;
  private readonly entries = new Map<string, Entry>();
  /** Keys requested once this pass: an entry is created on the second request only. */
  private readonly seen = new Set<string>();

  constructor(private readonly reader: CellReader) {}

  /**
   * Aggregates of sheet!r1:c1..r2:c2 (r2/c2 already clipped to the used range), or null when the caller
   * should scan directly (small range, first sighting, circular reference).
   */
  stats(pass: number, sheet: string, r1: number, c1: number, r2: number, c2: number): RangeStats | null {
    if ((r2 - r1 + 1) * (c2 - c1 + 1) < MIN_CELLS) return null;
    if (pass !== this.pass) {
      this.pass = pass;
      this.entries.clear();
      this.seen.clear();
    }
    const key = sheet + '\u0000' + r1 + ':' + c1 + ':' + c2;
    let e = this.entries.get(key);
    if (!e) {
      if (!this.seen.has(key)) {
        this.seen.add(key);
        return null;
      }
      const cap = Math.min(r2 - r1 + 1, 1024);
      e = {
        sheet, r1, c1, c2, n: 0,
        sum: new Float64Array(cap), count: new Float64Array(cap), countA: new Float64Array(cap),
        min: new Float64Array(cap), max: new Float64Array(cap), errAt: -1, errVal: null,
      };
      this.entries.set(key, e);
    }
    const target = r2 - r1; // row offset that must be accumulated
    if (e.n <= target && !this.extend(key, e, target)) return null;
    const i = target;
    return {
      sum: e.sum[i],
      count: e.count[i],
      countA: e.countA[i],
      min: e.min[i],
      max: e.max[i],
      error: e.errAt >= 0 && e.errAt <= i ? e.errVal : null,
    };
  }

  /** Accumulate rows up to offset `target`. False when the entry had to be dropped. */
  private extend(key: string, e: Entry, target: number): boolean {
    const reader = this.reader;
    const need = target + 1;
    e.sum = grow(e.sum, need);
    e.count = grow(e.count, need);
    e.countA = grow(e.countA, need);
    e.min = grow(e.min, need);
    e.max = grow(e.max, need);
    while (e.n <= target) {
      const i = e.n;
      const row = e.r1 + i;
      let sum = i ? e.sum[i - 1] : 0;
      let count = i ? e.count[i - 1] : 0;
      let countA = i ? e.countA[i - 1] : 0;
      let min = i ? e.min[i - 1] : Infinity;
      let max = i ? e.max[i - 1] : -Infinity;
      let err: FormulaError | null = null;
      const prevCirc = reader.circHit;
      reader.circHit = false;
      for (let c = e.c1; c <= e.c2; c++) {
        const v = reader.read(e.sheet, row, c);
        if (typeof v === 'number') {
          sum += v;
          count++;
          countA++;
          if (v < min) min = v;
          if (v > max) max = v;
        } else if (v !== null) {
          countA++;
          if (err === null && v instanceof FormulaError) err = v;
        }
      }
      const circ = reader.circHit;
      reader.circHit = prevCirc || circ;
      if (circ || this.entries.get(key) !== e) {
        this.entries.delete(key);
        return false;
      }
      if (e.n !== i) continue; // a nested read already accumulated this row
      // The arrays may have been replaced by a nested extend(); index through the entry.
      if (e.sum.length <= i) {
        e.sum = grow(e.sum, need);
        e.count = grow(e.count, need);
        e.countA = grow(e.countA, need);
        e.min = grow(e.min, need);
        e.max = grow(e.max, need);
      }
      e.sum[i] = sum;
      e.count[i] = count;
      e.countA[i] = countA;
      e.min[i] = min;
      e.max[i] = max;
      if (err !== null && e.errAt < 0) {
        e.errAt = i;
        e.errVal = err;
      }
      e.n = i + 1;
    }
    return true;
  }
}
