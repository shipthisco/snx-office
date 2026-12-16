/**
 * Dependency extraction (AST -> precedent cells and ranges), numeric cell keys and topological ordering.
 */
import type { Node } from './parser';
import { isVolatileFunction } from './functions/registry';
import { placeRef } from './template';

const COLS = 16384;
const ROWS = 1048576;

/** Numeric key for (sheet id, row, col); exact in float64 for sid < 2^19. */
export function cellKey(sid: number, row: number, col: number): number {
  return (sid * ROWS + row) * COLS + col;
}

export function decodeKey(key: number): { sid: number; row: number; col: number } {
  const col = key % COLS;
  const rest = (key - col) / COLS;
  const row = rest % ROWS;
  return { sid: (rest - row) / ROWS, row, col };
}

export interface DepRefs {
  cells: number[];
  /** Flat list of sid, r1, c1, r2, c2 tuples. */
  ranges: number[];
  volatile: boolean;
  /** The formula uses at least one defined name (its dependencies change when a name changes). */
  names: boolean;
}

/**
 * Walk an AST collecting static precedents. Defined names are expanded (guarded against recursion).
 * `sidOf` maps a sheet name as written (or null = own sheet) to a sheet id.
 */
export function collectDeps(
  ast: Node,
  sidOf: (sheet: string | null) => number,
  nameNode: (name: string) => Node | null,
  dr = 0,
  dc = 0,
): DepRefs {
  const out: DepRefs = { cells: [], ranges: [], volatile: false, names: false };
  const seenNames = new Set<string>();
  // (dr, dc): offset of a shared template AST (template.ts); defined names are always absolute
  let odr = dr;
  let odc = dc;
  const walk = (n: Node): void => {
    switch (n.t) {
      case 'ref': {
        const s = n.ref;
        if (s.sheet2 !== undefined) return;
        const p = placeRef(s, odr, odc);
        if (!p) return;
        const sid = sidOf(s.sheet);
        if (s.kind === 'cell') out.cells.push(cellKey(sid, p[0], p[1]));
        else out.ranges.push(sid, p[0], p[1], p[2], p[3]);
        return;
      }
      case 'bin':
        if (n.op === ':' && n.a.t === 'ref' && n.b.t === 'ref') {
          const a = n.a.ref;
          const b = n.b.ref;
          const sa = sidOf(a.sheet);
          const pa = placeRef(a, odr, odc);
          const pb = placeRef(b, odr, odc);
          if (pa && pb && a.sheet2 === undefined && b.sheet2 === undefined && sa === sidOf(b.sheet)) {
            out.ranges.push(sa, Math.min(pa[0], pb[0]), Math.min(pa[1], pb[1]), Math.max(pa[2], pb[2]), Math.max(pa[3], pb[3]));
            return;
          }
        }
        walk(n.a);
        walk(n.b);
        return;
      case 'un':
        walk(n.a);
        return;
      case 'func':
        if (isVolatileFunction(n.name)) out.volatile = true;
        for (const a of n.args) walk(a);
        return;
      case 'union':
        for (const a of n.items) walk(a);
        return;
      case 'name': {
        out.names = true;
        const key = n.name.toUpperCase();
        if (seenNames.has(key)) return;
        seenNames.add(key);
        const target = nameNode(n.name);
        if (target) {
          const sr = odr;
          const sc = odc;
          odr = odc = 0;
          walk(target);
          odr = sr;
          odc = sc;
        }
        return;
      }
      default:
        return;
    }
  };
  walk(ast);
  return out;
}

/**
 * Tarjan's SCC over the "dependents" graph from the given roots. Returns nodes in evaluation order
 * (precedents before dependents) and the set of nodes on a cycle (SCC of size > 1 or self-loop).
 * Iterative, so deep dependency chains do not overflow the stack.
 */
export function topoOrder(roots: Iterable<number>, neighbors: (key: number) => number[]): { order: number[]; cyclic: Set<number> } {
  const index = new Map<number, number>();
  const low: number[] = [];
  const onStack: boolean[] = [];
  const stack: number[] = [];
  const fNode: number[] = [];
  const fNbrs: number[][] = [];
  const fPos: number[] = [];
  const emitted: number[] = [];
  const cyclic = new Set<number>();
  let counter = 0;

  const push = (v: number): void => {
    index.set(v, counter);
    low[counter] = counter;
    onStack[counter] = true;
    counter++;
    stack.push(v);
    fNode.push(v);
    fNbrs.push(neighbors(v));
    fPos.push(0);
  };

  for (const root of roots) {
    if (index.has(root)) continue;
    push(root);
    while (fNode.length > 0) {
      const top = fNode.length - 1;
      const v = fNode[top];
      const vi = index.get(v) as number;
      const ns = fNbrs[top];
      if (fPos[top] < ns.length) {
        const w = ns[fPos[top]++];
        const wi = index.get(w);
        if (wi === undefined) push(w);
        else if (onStack[wi]) {
          if (wi < low[vi]) low[vi] = wi;
          if (w === v) cyclic.add(v);
        }
        continue;
      }
      fNode.pop();
      fNbrs.pop();
      fPos.pop();
      if (low[vi] === vi) {
        let w: number;
        const start = emitted.length;
        do {
          w = stack.pop() as number;
          onStack[index.get(w) as number] = false;
          emitted.push(w);
        } while (w !== v);
        if (emitted.length - start > 1) for (let i = start; i < emitted.length; i++) cyclic.add(emitted[i]);
      }
      if (fNode.length > 0) {
        const pi = index.get(fNode[fNode.length - 1]) as number;
        if (low[vi] < low[pi]) low[pi] = low[vi];
      }
    }
  }
  emitted.reverse();
  return { order: emitted, cyclic };
}
