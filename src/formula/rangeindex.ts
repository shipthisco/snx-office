/**
 * Spatial index of range precedents, so a change to one cell finds the formulas whose ranges contain it
 * without scanning every formula.
 *
 * Each distinct range (sheet + bounds) is one RangeEntry shared by all formulas that use it, and is a node of
 * the dependency graph (`node`, a negative id): cell -> range node -> formulas. So a range used by 100k
 * formulas costs one edge per contained cell plus one per formula, never cells x formulas.
 *
 * Ranges with the same sheet, top row and column span form a family (running totals: $A$1:A1, $A$1:A2, ...).
 * Inside a family a cell only links to the smallest member containing it, and each member links to the next
 * larger one (which contains it). That keeps running totals linear instead of quadratic.
 *
 * Families are filed by their bounding box:
 *  - small boxes (<= SMALL_COLS columns, <= SMALL_BLOCKS 256-row blocks): in every (column, row-block) bucket
 *    they cover -> lookup is one Map hit;
 *  - tall boxes (A:A, A1:A50000): per column -> lookup scans the families of that one column;
 *  - wide boxes (1:1, A1:Z10): per sheet list -> scanned with a bounds check (rare in practice).
 */

export interface RangeEntry {
  readonly sid: number;
  readonly r1: number;
  readonly c1: number;
  readonly r2: number;
  readonly c2: number;
  readonly id: string;
  /** Graph node id of this range (negative, never collides with cell keys). */
  readonly node: number;
  /** Keys of formula cells that reference this range. */
  readonly deps: Set<number>;
}

interface Family {
  readonly sid: number;
  readonly r1: number;
  readonly c1: number;
  readonly c2: number;
  readonly key: string;
  /** Members; sorted by r2 when `sorted`. */
  members: Entry[];
  sorted: boolean;
  /** Bottom row the family is filed with (max member r2). */
  filedR2: number;
}

interface Entry extends RangeEntry {
  readonly family: Family;
}

const BLOCK_SHIFT = 8;
const SMALL_COLS = 16;
const SMALL_BLOCKS = 16;
const BLOCKS_PER_COL = 1 << (20 - BLOCK_SHIFT);

interface SheetIndex {
  buckets: Map<number, Set<Family>>;
  tall: Map<number, Set<Family>>;
  wide: Set<Family>;
}

function addTo<K>(map: Map<K, Set<Family>>, key: K, f: Family): void {
  let s = map.get(key);
  if (!s) map.set(key, (s = new Set()));
  s.add(f);
}

function removeFrom<K>(map: Map<K, Set<Family>>, key: K, f: Family): void {
  const s = map.get(key);
  if (!s) return;
  s.delete(f);
  if (s.size === 0) map.delete(key);
}

export class RangeIndex {
  private readonly sheets = new Map<number, SheetIndex>();
  private readonly byId = new Map<string, Entry>();
  private readonly byNode = new Map<number, Entry>();
  private readonly families = new Map<string, Family>();
  private nextNode = -1;

  get size(): number {
    return this.byId.size;
  }

  /** Get or create the shared entry for a range and record `dep` as a dependent. */
  acquire(sid: number, r1: number, c1: number, r2: number, c2: number, dep: number): RangeEntry {
    const id = sid + ':' + r1 + ':' + c1 + ':' + r2 + ':' + c2;
    let e = this.byId.get(id);
    if (!e) {
      const fkey = sid + ':' + r1 + ':' + c1 + ':' + c2;
      let f = this.families.get(fkey);
      if (!f) {
        f = { sid, r1, c1, c2, key: fkey, members: [], sorted: true, filedR2: -1 };
        this.families.set(fkey, f);
      }
      e = { sid, r1, c1, r2, c2, id, node: this.nextNode--, deps: new Set(), family: f };
      const m = f.members;
      if (m.length && m[m.length - 1].r2 > r2) f.sorted = false;
      m.push(e);
      this.byId.set(id, e);
      this.byNode.set(e.node, e);
      if (r2 > f.filedR2) this.refile(f, r2);
    }
    e.deps.add(dep);
    return e;
  }

  /** Remove `dep` from an entry; drops the entry when nobody uses it. */
  release(entry: RangeEntry, dep: number): void {
    const e = entry as Entry;
    e.deps.delete(dep);
    if (e.deps.size !== 0 || this.byId.get(e.id) !== e) return;
    this.byId.delete(e.id);
    this.byNode.delete(e.node);
    const f = e.family;
    const i = f.members.indexOf(e);
    if (i >= 0) f.members.splice(i, 1);
    if (f.members.length === 0) {
      this.families.delete(f.key);
      this.refile(f, -1);
      return;
    }
    let max = -1;
    for (const m of f.members) if (m.r2 > max) max = m.r2;
    if (max !== f.filedR2) this.refile(f, max);
  }

  clear(): void {
    this.sheets.clear();
    this.byId.clear();
    this.byNode.clear();
    this.families.clear();
  }

  /** Entry for a graph node id (negative), if it still exists. */
  entryOfNode(node: number): RangeEntry | undefined {
    return this.byNode.get(node);
  }

  /** The next larger member of the entry's family (it contains every cell of the entry). */
  nextInFamily(entry: RangeEntry): RangeEntry | undefined {
    const f = (entry as Entry).family;
    const m = this.sortedMembers(f);
    const i = lowerBound(m, entry.r2 + 1);
    return i < m.length ? m[i] : undefined;
  }

  /**
   * Call fn for the range nodes a change of the cell must reach: per family containing the cell, the
   * smallest member containing it (larger members are reached through nextInFamily()).
   */
  forEachContaining(sid: number, row: number, col: number, fn: (e: RangeEntry) => void): void {
    const idx = this.sheets.get(sid);
    if (!idx) return;
    if (idx.buckets.size) {
      const b = idx.buckets.get(col * BLOCKS_PER_COL + (row >> BLOCK_SHIFT));
      if (b) for (const f of b) this.visit(f, row, col, fn);
    }
    if (idx.tall.size) {
      const t = idx.tall.get(col);
      if (t) for (const f of t) this.visit(f, row, col, fn);
    }
    if (idx.wide.size) for (const f of idx.wide) this.visit(f, row, col, fn);
  }

  /** Call fn for every entry that contains the cell (all family members; for diagnostics/dependentsOf). */
  forEachEntryContaining(sid: number, row: number, col: number, fn: (e: RangeEntry) => void): void {
    this.forEachContaining(sid, row, col, (first) => {
      for (let e: RangeEntry | undefined = first; e; e = this.nextInFamily(e)) fn(e);
    });
  }

  private visit(f: Family, row: number, col: number, fn: (e: RangeEntry) => void): void {
    if (row < f.r1 || row > f.filedR2 || col < f.c1 || col > f.c2) return;
    const m = this.sortedMembers(f);
    const i = lowerBound(m, row);
    if (i < m.length) fn(m[i]);
  }

  private sortedMembers(f: Family): Entry[] {
    if (!f.sorted) {
      f.members.sort((a, b) => a.r2 - b.r2);
      f.sorted = true;
    }
    return f.members;
  }

  /** Move a family's filing to a new bottom row (-1 = remove). */
  private refile(f: Family, r2: number): void {
    if (f.filedR2 >= 0) this.file(f, f.filedR2, false);
    f.filedR2 = r2;
    if (r2 >= 0) this.file(f, r2, true);
  }

  private file(f: Family, r2: number, add: boolean): void {
    let idx = this.sheets.get(f.sid);
    if (!idx) {
      if (!add) return;
      idx = { buckets: new Map(), tall: new Map(), wide: new Set() };
      this.sheets.set(f.sid, idx);
    }
    const width = f.c2 - f.c1 + 1;
    if (width > SMALL_COLS) {
      if (add) idx.wide.add(f);
      else idx.wide.delete(f);
      return;
    }
    const b1 = f.r1 >> BLOCK_SHIFT;
    const b2 = r2 >> BLOCK_SHIFT;
    const op = add ? addTo : removeFrom;
    if (b2 - b1 + 1 > SMALL_BLOCKS) {
      for (let c = f.c1; c <= f.c2; c++) op(idx.tall, c, f);
      return;
    }
    for (let c = f.c1; c <= f.c2; c++) for (let b = b1; b <= b2; b++) op(idx.buckets, c * BLOCKS_PER_COL + b, f);
  }
}

/** First index whose r2 >= row (members sorted by r2). */
function lowerBound(m: Entry[], row: number): number {
  let lo = 0;
  let hi = m.length;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (m[mid].r2 < row) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}
