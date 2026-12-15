/**
 * Merged-cell index. Merges are bucketed by 64-row bands so "which merge covers (r, c)" is a short
 * scan of one bucket, independent of the total number of merges.
 */
import type { Range } from './types';
import { rangesIntersect } from './refs';

const BAND_BITS = 6;

export class MergeIndex {
  private list: Range[] = [];
  private bands = new Map<number, Range[]>();
  version = 0;

  get all(): readonly Range[] {
    return this.list;
  }

  get size(): number {
    return this.list.length;
  }

  /** Add a merge; returns false if it overlaps an existing one or is a single cell. */
  add(r: Range): boolean {
    if (r.r1 === r.r2 && r.c1 === r.c2) return false;
    if (this.intersecting(r).length) return false;
    const m = { ...r };
    this.list.push(m);
    this.index(m);
    this.version++;
    return true;
  }

  /** Remove merges intersecting r; returns the removed ones. */
  removeIntersecting(r: Range): Range[] {
    const hit = this.intersecting(r);
    if (!hit.length) return hit;
    const set = new Set(hit);
    this.list = this.list.filter((m) => !set.has(m));
    this.rebuild();
    return hit;
  }

  /** The merge containing (row, col), if any. */
  find(row: number, col: number): Range | undefined {
    const b = this.bands.get(row >> BAND_BITS);
    if (!b) return undefined;
    for (const m of b) if (row >= m.r1 && row <= m.r2 && col >= m.c1 && col <= m.c2) return m;
    return undefined;
  }

  intersecting(r: Range): Range[] {
    if (!this.list.length) return [];
    const out = new Set<Range>();
    const b1 = r.r1 >> BAND_BITS;
    const b2 = r.r2 >> BAND_BITS;
    if (b2 - b1 > this.bands.size) {
      for (const m of this.list) if (rangesIntersect(m, r)) out.add(m);
    } else {
      for (let b = b1; b <= b2; b++) for (const m of this.bands.get(b) ?? []) if (rangesIntersect(m, r)) out.add(m);
    }
    return [...out];
  }

  /** Grow a range until it fully contains every merge it touches (selection expansion). */
  expand(r: Range): Range {
    const out = { ...r };
    for (let changed = true; changed; ) {
      changed = false;
      for (const m of this.intersecting(out)) {
        if (m.r1 < out.r1) { out.r1 = m.r1; changed = true; }
        if (m.c1 < out.c1) { out.c1 = m.c1; changed = true; }
        if (m.r2 > out.r2) { out.r2 = m.r2; changed = true; }
        if (m.c2 > out.c2) { out.c2 = m.c2; changed = true; }
      }
    }
    return out;
  }

  /** Replace the whole list (used by structural edits). */
  setAll(ranges: Range[]): void {
    this.list = ranges.map((r) => ({ ...r }));
    this.rebuild();
  }

  private rebuild(): void {
    this.bands.clear();
    for (const m of this.list) this.index(m);
    this.version++;
  }

  private index(m: Range): void {
    for (let b = m.r1 >> BAND_BITS, e = m.r2 >> BAND_BITS; b <= e; b++) {
      let arr = this.bands.get(b);
      if (!arr) this.bands.set(b, (arr = []));
      arr.push(m);
    }
  }
}
