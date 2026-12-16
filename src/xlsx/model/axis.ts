/**
 * Sparse per-index properties for rows or columns (height/width, hidden, style, outline).
 * Only indices that differ from the sheet default are stored. A version counter lets the view cache
 * pixel offsets and rebuild them only after a change.
 */
export class AxisProps<T extends object> {
  private map = new Map<number, T>();
  private sorted: number[] | null = null;
  /** Incremented on every change. */
  version = 0;

  get(i: number): T | undefined {
    return this.map.get(i);
  }

  /** Merge props into index i (undefined values delete keys). Empty props remove the entry. */
  set(i: number, props: Partial<T>): void {
    const cur = { ...(this.map.get(i) ?? {}) } as Record<string, unknown>;
    for (const [k, v] of Object.entries(props)) {
      if (v === undefined) delete cur[k];
      else cur[k] = v;
    }
    if (Object.keys(cur).length === 0) {
      if (this.map.delete(i)) this.touch();
      return;
    }
    if (!this.map.has(i)) this.sorted = null;
    this.map.set(i, cur as T);
    this.version++;
  }

  replace(i: number, props: T | undefined): void {
    if (!props || Object.keys(props).length === 0) {
      if (this.map.delete(i)) this.touch();
      return;
    }
    if (!this.map.has(i)) this.sorted = null;
    this.map.set(i, props);
    this.version++;
  }

  delete(i: number): void {
    if (this.map.delete(i)) this.touch();
  }

  get size(): number {
    return this.map.size;
  }

  /** Indices with properties, ascending. */
  indices(): number[] {
    if (!this.sorted) this.sorted = [...this.map.keys()].sort((a, b) => a - b);
    return this.sorted;
  }

  forEach(fn: (props: T, i: number) => void): void {
    for (const i of this.indices()) fn(this.map.get(i)!, i);
  }

  /** Copy of the entries with index in [lo, hi] (undo snapshots). */
  entries(lo = 0, hi = Number.MAX_SAFE_INTEGER): [number, T][] {
    const out: [number, T][] = [];
    const idx = this.indices();
    let a = 0;
    let b = idx.length;
    while (a < b) {
      const m = (a + b) >> 1;
      if (idx[m]! < lo) a = m + 1;
      else b = m;
    }
    for (let k = a; k < idx.length && idx[k]! <= hi; k++) out.push([idx[k]!, { ...this.map.get(idx[k]!)! }]);
    return out;
  }

  /** Replace the entries with index in [lo, hi] by `entries` (undo restore). */
  restore(entries: [number, T][], lo = 0, hi = Number.MAX_SAFE_INTEGER): void {
    for (const [i] of this.entries(lo, hi)) this.map.delete(i);
    for (const [i, p] of entries) this.map.set(i, { ...p });
    this.touch();
  }

  /** Shift indices >= at by count (count < 0 deletes [at, at-count)). */
  shift(at: number, count: number): void {
    if (count === 0) return;
    const next = new Map<number, T>();
    for (const [i, p] of this.map) {
      if (i < at) next.set(i, p);
      else if (count < 0 && i < at - count) continue;
      else next.set(i + count, p);
    }
    this.map = next;
    this.touch();
  }

  private touch(): void {
    this.sorted = null;
    this.version++;
  }
}
