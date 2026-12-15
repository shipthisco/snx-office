/**
 * Status-bar statistics of a selection (Sum, Average, Count, Numerical count, Min, Max). Iterates the
 * packed column blocks of existing cells only, so a whole-column selection costs the number of cells in
 * it, not 1,048,576. Large selections are processed in time slices so the UI stays responsive.
 */
import type { Range, Sheet } from '../model';
import { T_BLANK, T_NUM, BLOCK_BITS, BLOCK_SIZE } from '../model';

export interface SelectionStats {
  /** Non-empty cells. */
  count: number;
  /** Numeric cells. */
  numCount: number;
  sum: number;
  min: number;
  max: number;
  average: number;
}

export function emptyStats(): SelectionStats {
  return { count: 0, numCount: 0, sum: 0, min: Infinity, max: -Infinity, average: 0 };
}

/** One column slice of one range. */
interface Job {
  c: number;
  r1: number;
  r2: number;
}

function jobsFor(sheet: Sheet, ranges: Range[]): Job[] {
  const s = sheet.cells;
  const jobs: Job[] = [];
  for (const r of ranges) {
    const r2 = Math.min(r.r2, s.maxRow);
    const c2 = Math.min(r.c2, s.maxCol);
    for (let c = r.c1; c <= c2; c++) if (s.cols[c] && r.r1 <= r2) jobs.push({ c, r1: r.r1, r2 });
  }
  return jobs;
}

/** Accumulate one column slice, honouring hidden rows (skipped, as Excel's status bar does for filters). */
function runJob(sheet: Sheet, j: Job, acc: SelectionStats, hidden: ((r: number) => boolean) | null): void {
  const col = sheet.cells.cols[j.c];
  if (!col) return;
  for (let bi = j.r1 >> BLOCK_BITS, be = j.r2 >> BLOCK_BITS; bi <= be; bi++) {
    const b = col.blocks[bi];
    if (!b || b.count === 0) continue;
    const base = bi << BLOCK_BITS;
    const from = Math.max(j.r1, base) - base;
    const to = Math.min(j.r2, base + BLOCK_SIZE - 1) - base;
    const t = b.t;
    const n = b.n;
    for (let i = from; i <= to; i++) {
      const ty = t[i]!;
      if (ty <= T_BLANK) continue;
      if (hidden && hidden(base + i)) continue;
      acc.count++;
      if (ty === T_NUM) {
        const v = n[i]!;
        acc.numCount++;
        acc.sum += v;
        if (v < acc.min) acc.min = v;
        if (v > acc.max) acc.max = v;
      }
    }
  }
}

function finish(acc: SelectionStats): SelectionStats {
  acc.average = acc.numCount ? acc.sum / acc.numCount : 0;
  return acc;
}

/** Synchronous computation (tests, small selections). */
export function computeStats(sheet: Sheet, ranges: Range[], hidden: ((r: number) => boolean) | null = null): SelectionStats {
  const acc = emptyStats();
  for (const j of jobsFor(sheet, ranges)) runJob(sheet, j, acc, hidden);
  return finish(acc);
}

/**
 * Compute stats, calling `done` with the result. Small selections finish synchronously; large ones are
 * sliced (~6 ms per slice). Returns a cancel function (call it when the selection changes again).
 */
export function computeStatsAsync(
  sheet: Sheet, ranges: Range[], hidden: ((r: number) => boolean) | null, done: (s: SelectionStats) => void
): () => void {
  const jobs = jobsFor(sheet, ranges);
  const acc = emptyStats();
  let cancelled = false;
  let k = 0;
  const slice = (): boolean => {
    const t0 = performance.now();
    while (k < jobs.length) {
      runJob(sheet, jobs[k++]!, acc, hidden);
      if (performance.now() - t0 > 6) return false;
    }
    return true;
  };
  if (slice()) {
    done(finish(acc));
    return () => {};
  }
  let timer: ReturnType<typeof setTimeout> | 0 = 0;
  const tick = (): void => {
    timer = 0;
    if (cancelled) return;
    if (slice()) done(finish(acc));
    else timer = setTimeout(tick, 0);
  };
  timer = setTimeout(tick, 0);
  return () => {
    cancelled = true;
    if (timer) clearTimeout(timer);
  };
}
