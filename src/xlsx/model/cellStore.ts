/**
 * Columnar, packed cell storage. Each column is split into blocks of 1024 rows; a block holds typed
 * arrays (type tag, number/string-id payload, style index, formula id). There is no object per cell, so
 * a 1M-cell sheet costs ~17 MB and creates almost no garbage. Blocks are allocated only where cells
 * exist, so sparse sheets (a cell at row 1,000,000) stay cheap.
 */

export const BLOCK_BITS = 10;
export const BLOCK_SIZE = 1 << BLOCK_BITS;
const MASK = BLOCK_SIZE - 1;

/** Type tags. EMPTY = no cell at all. BLANK = cell exists (style / formula) but has no value. */
export const T_EMPTY = 0;
export const T_BLANK = 1;
export const T_NUM = 2;
/** payload = string id in the workbook StringTable. */
export const T_STR = 3;
/** payload = 0 / 1. */
export const T_BOOL = 4;
/** payload = index into ERROR_CODES. */
export const T_ERR = 5;

export class Block {
  readonly t = new Uint8Array(BLOCK_SIZE);
  readonly n = new Float64Array(BLOCK_SIZE);
  s: Int32Array | null = null;
  f: Int32Array | null = null;
  count = 0;
}

export class Column {
  blocks: (Block | undefined)[] = [];
}

export class CellStore {
  cols: (Column | undefined)[] = [];
  /** Upper bounds of rows/cols that may hold cells (may be stale-high after deletes). */
  maxRow = -1;
  maxCol = -1;

  private block(r: number, c: number): Block | undefined {
    const col = this.cols[c];
    return col ? col.blocks[r >> BLOCK_BITS] : undefined;
  }

  private ensureBlock(r: number, c: number): Block {
    let col = this.cols[c];
    if (!col) {
      col = new Column();
      this.cols[c] = col;
    }
    const bi = r >> BLOCK_BITS;
    let b = col.blocks[bi];
    if (!b) {
      b = new Block();
      col.blocks[bi] = b;
    }
    if (r > this.maxRow) this.maxRow = r;
    if (c > this.maxCol) this.maxCol = c;
    return b;
  }

  type(r: number, c: number): number {
    const b = this.block(r, c);
    return b ? b.t[r & MASK]! : T_EMPTY;
  }

  payload(r: number, c: number): number {
    const b = this.block(r, c);
    return b ? b.n[r & MASK]! : 0;
  }

  style(r: number, c: number): number {
    const b = this.block(r, c);
    return b && b.s ? b.s[r & MASK]! : 0;
  }

  formulaId(r: number, c: number): number {
    const b = this.block(r, c);
    return b && b.f ? b.f[r & MASK]! : 0;
  }

  /** Set type + payload. Setting T_EMPTY on a cell with style/formula keeps it as T_BLANK. */
  setValue(r: number, c: number, t: number, n: number): void {
    if (t === T_EMPTY) {
      const b = this.block(r, c);
      if (!b) return;
      const i = r & MASK;
      const keep = (b.s && b.s[i]) || (b.f && b.f[i]);
      this.put(b, i, keep ? T_BLANK : T_EMPTY);
      b.n[i] = 0;
      return;
    }
    const b = this.ensureBlock(r, c);
    const i = r & MASK;
    this.put(b, i, t);
    b.n[i] = n;
  }

  setStyle(r: number, c: number, s: number): void {
    if (s === 0) {
      const b = this.block(r, c);
      if (!b || !b.s) return;
      b.s[r & MASK] = 0;
      return;
    }
    const b = this.ensureBlock(r, c);
    const i = r & MASK;
    if (!b.s) b.s = new Int32Array(BLOCK_SIZE);
    b.s[i] = s;
    if (b.t[i] === T_EMPTY) this.put(b, i, T_BLANK);
  }

  setFormulaId(r: number, c: number, fid: number): void {
    if (fid === 0) {
      const b = this.block(r, c);
      if (!b || !b.f) return;
      b.f[r & MASK] = 0;
      return;
    }
    const b = this.ensureBlock(r, c);
    const i = r & MASK;
    if (!b.f) b.f = new Int32Array(BLOCK_SIZE);
    b.f[i] = fid;
    if (b.t[i] === T_EMPTY) this.put(b, i, T_BLANK);
  }

  /** Remove the cell entirely (value, style, formula). */
  clear(r: number, c: number): void {
    const b = this.block(r, c);
    if (!b) return;
    const i = r & MASK;
    this.put(b, i, T_EMPTY);
    b.n[i] = 0;
    if (b.s) b.s[i] = 0;
    if (b.f) b.f[i] = 0;
  }

  private put(b: Block, i: number, t: number): void {
    const was = b.t[i]!;
    if (was === T_EMPTY && t !== T_EMPTY) b.count++;
    else if (was !== T_EMPTY && t === T_EMPTY) b.count--;
    b.t[i] = t;
  }

  /** Visit existing cells of one column within [r1, r2], in row order. */
  forEachInColumn(c: number, r1: number, r2: number, fn: (r: number, b: Block, i: number) => void): void {
    const col = this.cols[c];
    if (!col) return;
    const last = Math.min(r2, this.maxRow);
    for (let bi = r1 >> BLOCK_BITS, be = last >> BLOCK_BITS; bi <= be; bi++) {
      const b = col.blocks[bi];
      if (!b || b.count === 0) continue;
      const base = bi << BLOCK_BITS;
      const from = Math.max(r1, base) - base;
      const to = Math.min(last, base + MASK) - base;
      const t = b.t;
      for (let i = from; i <= to; i++) if (t[i] !== T_EMPTY) fn(base + i, b, i);
    }
  }

  /** Column-major visit of existing cells in a range (cheap for SUM(A:A)-style scans). */
  forEachInRange(r1: number, c1: number, r2: number, c2: number, fn: (r: number, c: number, b: Block, i: number) => void): void {
    const ce = Math.min(c2, this.maxCol);
    for (let c = c1; c <= ce; c++) this.forEachInColumn(c, r1, r2, (r, b, i) => fn(r, c, b, i));
  }

  /**
   * Row-major visit of all cells (writer, CSV). Calls rowStart once per row that has cells, then
   * cell(r, c, b, i) for each existing cell in column order.
   */
  forEachRowMajor(cell: (r: number, c: number, b: Block, i: number) => void, rowStart?: (r: number) => void): void {
    const maxBlock = this.maxRow >> BLOCK_BITS;
    const colsHere: number[] = [];
    const blocksHere: Block[] = [];
    for (let bi = 0; bi <= maxBlock; bi++) {
      colsHere.length = 0;
      blocksHere.length = 0;
      for (let c = 0; c <= this.maxCol; c++) {
        const b = this.cols[c]?.blocks[bi];
        if (b && b.count > 0) {
          colsHere.push(c);
          blocksHere.push(b);
        }
      }
      if (colsHere.length === 0) continue;
      const base = bi << BLOCK_BITS;
      for (let i = 0; i < BLOCK_SIZE; i++) {
        let started = false;
        for (let k = 0; k < colsHere.length; k++) {
          const b = blocksHere[k]!;
          if (b.t[i] === T_EMPTY) continue;
          if (!started) {
            started = true;
            rowStart?.(base + i);
          }
          cell(base + i, colsHere[k]!, b, i);
        }
      }
    }
  }

  /** True if any cell exists in row r. */
  rowHasCells(r: number): boolean {
    const bi = r >> BLOCK_BITS;
    const i = r & MASK;
    for (let c = 0; c <= this.maxCol; c++) {
      const b = this.cols[c]?.blocks[bi];
      if (b && b.t[i] !== T_EMPTY) return true;
    }
    return false;
  }

  /** Recompute exact maxRow / maxCol (after deletions). */
  recomputeBounds(): void {
    let maxRow = -1;
    let maxCol = -1;
    for (let c = 0; c < this.cols.length; c++) {
      const col = this.cols[c];
      if (!col) continue;
      for (let bi = col.blocks.length - 1; bi >= 0; bi--) {
        const b = col.blocks[bi];
        if (!b || b.count === 0) continue;
        for (let i = MASK; i >= 0; i--) {
          if (b.t[i] !== T_EMPTY) {
            const r = (bi << BLOCK_BITS) + i;
            if (r > maxRow) maxRow = r;
            break;
          }
        }
        maxCol = c;
        break;
      }
    }
    this.maxRow = maxRow;
    this.maxCol = maxCol;
  }

  /** Copy every slot of (r1,c) to (r2,c) within one column, overwriting the target. */
  private moveCell(col: Column, from: number, to: number): void {
    const sb = col.blocks[from >> BLOCK_BITS];
    const si = from & MASK;
    const st = sb ? sb.t[si]! : T_EMPTY;
    let tb = col.blocks[to >> BLOCK_BITS];
    const ti = to & MASK;
    if (st === T_EMPTY) {
      if (tb && tb.t[ti] !== T_EMPTY) {
        this.put(tb, ti, T_EMPTY);
        tb.n[ti] = 0;
        if (tb.s) tb.s[ti] = 0;
        if (tb.f) tb.f[ti] = 0;
      }
      return;
    }
    if (!tb) {
      tb = new Block();
      col.blocks[to >> BLOCK_BITS] = tb;
    }
    this.put(tb, ti, st);
    tb.n[ti] = sb!.n[si]!;
    const s = sb!.s ? sb!.s[si]! : 0;
    if (s || tb.s) (tb.s ??= new Int32Array(BLOCK_SIZE))[ti] = s;
    const f = sb!.f ? sb!.f[si]! : 0;
    if (f || tb.f) (tb.f ??= new Int32Array(BLOCK_SIZE))[ti] = f;
  }

  private clearIn(col: Column, r: number): void {
    const b = col.blocks[r >> BLOCK_BITS];
    if (!b) return;
    const i = r & MASK;
    this.put(b, i, T_EMPTY);
    b.n[i] = 0;
    if (b.s) b.s[i] = 0;
    if (b.f) b.f[i] = 0;
  }

  /** Shift rows >= at by count (count < 0 deletes rows [at, at-count)). */
  shiftRows(at: number, count: number): void {
    if (count === 0 || this.maxRow < at) {
      if (count < 0) this.clearRows(at, at - count - 1);
      return;
    }
    const maxRow = this.maxRow;
    for (const col of this.cols) {
      if (!col) continue;
      if (count > 0) {
        for (let r = maxRow; r >= at; r--) this.moveCell(col, r, r + count);
        for (let r = at; r < at + count; r++) this.clearIn(col, r);
      } else {
        const del = -count;
        for (let r = at; r <= maxRow; r++) {
          if (r + del <= maxRow) this.moveCell(col, r + del, r);
          else this.clearIn(col, r);
        }
      }
    }
    this.maxRow = count > 0 ? maxRow + count : Math.max(at - 1, maxRow + count);
  }

  private clearRows(r1: number, r2: number): void {
    for (let c = 0; c <= this.maxCol; c++) for (let r = r1; r <= Math.min(r2, this.maxRow); r++) this.clear(r, c);
  }

  /** Shift cols >= at by count (count < 0 deletes). */
  shiftCols(at: number, count: number): void {
    if (count > 0) {
      if (at <= this.maxCol) {
        while (this.cols.length < at) this.cols.push(undefined);
        this.cols.splice(at, 0, ...new Array<Column | undefined>(count));
        this.maxCol += count;
      }
    } else if (count < 0) {
      if (at <= this.maxCol) this.cols.splice(at, -count);
      this.maxCol = Math.max(-1, this.maxCol + count);
    }
  }
}
