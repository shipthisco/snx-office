/**
 * Table layout: column widths from the grid (scaled for percentage / autofit overflow), cell margins, cell
 * content flows, row heights (with trHeight rules and vertical merges), table-style conditional formatting
 * (tblLook) for shading/borders and per-edge border resolution. Rows are placed by flow.ts / paginate.ts.
 */
import type { Border, CellMargins, DocxDocument, Shading, Style, StyleResolver, Table, TableBorders, TableCell, TableLook, TableRow, Width } from '../model';
import { resolveColor, shadingFill } from '../model';
import type { BorderSpec, Flow } from './types';

export type { BorderSpec };

export interface CellBox {
  cell: TableCell;
  col: number;
  span: number;
  /** Left edge relative to the table's left edge, px, and outer width. */
  x: number;
  w: number;
  padT: number;
  padB: number;
  padL: number;
  padR: number;
  flow: Flow;
  shd: string | null;
  top: BorderSpec | null;
  /** The cell's own top border before the shared-edge resolution with the row above. */
  top0: BorderSpec | null;
  bottom: BorderSpec | null;
  left: BorderSpec | null;
  right: BorderSpec | null;
  vMerge?: 'restart' | 'continue';
  /** Rows spanned by a vertical merge (1 when not merged). */
  rowSpan: number;
  vAlign: string;
  /** Content height + vertical padding, px. */
  need: number;
}

/**
 * A laid-out row. Row boxes are immutable once a layout is returned, so an unchanged row's box is reused as is by
 * the next layout of the table (identity = "this row did not change"), which the engine uses to restart and
 * converge pagination inside a table.
 */
export interface RowBox {
  row: TableRow;
  cells: CellBox[];
  height: number;
  header: boolean;
  cantSplit: boolean;
  /** Reuse check: row/cell props, cell blocks and their revisions when the box was built. */
  sig: unknown[];
  /** Position-dependent formatting key (first/last/header/banding). */
  key: number;
  /** Has list-numbered paragraphs (their labels depend on the rest of the document). */
  numbered: boolean;
  listVersion: number;
  /** The cells of the row above when the shared top edges were resolved. */
  above: CellBox[] | null;
}

export interface TableLayout {
  table: Table;
  rev: number;
  avail: number;
  gen: number;
  listVersion: number;
  /** Inputs that invalidate every row. */
  props: Table['props'];
  grid: number[];
  vmerge: boolean;
  /** Offset from the column's left edge, px, and total width. */
  x: number;
  w: number;
  rows: RowBox[];
  /** Leading rows marked as header rows (repeated on each page). */
  headerRows: number;
}

export interface TableDeps {
  doc: DocxDocument;
  resolver: StyleResolver;
  /** Lay out a cell's blocks in `width` px with the cell's style context. */
  flow(cell: TableCell, width: number, tableStyle: string | undefined, conds: string[]): Flow;
}

const DEFAULT_MAR = 108; // twips, Word's default left/right cell margin

function px(w: Width | undefined, avail: number): number | undefined {
  if (!w) return undefined;
  if (w.type === 'dxa') return w.w / 15;
  if (w.type === 'pct') return (avail * w.w) / 5000;
  if (w.type === 'nil') return 0;
  return undefined;
}

export function borderSpec(doc: DocxDocument, b: Border | undefined): BorderSpec | null {
  if (!b || b.val === 'nil' || b.val === 'none') return null;
  const color = resolveColor(doc.theme, { val: b.color, themeColor: b.themeColor, themeTint: b.themeTint, themeShade: b.themeShade });
  let width = Math.max(0.75, ((b.sz ?? 4) / 8) * (4 / 3));
  let style = 'solid';
  if (b.val === 'double') {
    style = 'double';
    width = Math.max(3, width * 3);
  } else if (b.val === 'dotted') style = 'dotted';
  else if (/dash/i.test(b.val)) style = 'dashed';
  else if (/thick/i.test(b.val)) width = Math.max(width, 2);
  return { width, color: '#' + (color ?? '000000'), style };
}

function heavier(a: BorderSpec | null, b: BorderSpec | null): BorderSpec | null {
  if (!a) return b;
  if (!b) return a;
  return b.width > a.width ? b : a;
}

function parseLook(l: TableLook | undefined): Required<Pick<TableLook, 'firstRow' | 'lastRow' | 'firstColumn' | 'lastColumn' | 'noHBand' | 'noVBand'>> {
  const v = l?.val ? parseInt(l.val, 16) : 0x04a0;
  return {
    firstRow: l?.firstRow ?? !!(v & 0x20),
    lastRow: l?.lastRow ?? !!(v & 0x40),
    firstColumn: l?.firstColumn ?? !!(v & 0x80),
    lastColumn: l?.lastColumn ?? !!(v & 0x100),
    noHBand: l?.noHBand ?? !!(v & 0x200),
    noVBand: l?.noVBand ?? !!(v & 0x400),
  };
}

interface StyleBits {
  borders: TableBorders;
  cellMar: CellMargins;
  shd?: Shading;
  chain: Style[];
}

function styleBits(resolver: StyleResolver, t: Table): StyleBits {
  const id = t.props.style ?? resolver.defaultTableStyle();
  const chain = resolver.chain(id);
  const borders: TableBorders = {};
  const cellMar: CellMargins = {};
  let shd: Shading | undefined;
  for (const s of chain) {
    Object.assign(borders, s.tblPr?.borders ?? {});
    Object.assign(cellMar, s.tblPr?.cellMar ?? {});
    if (s.tblPr?.shd) shd = s.tblPr.shd;
    if (s.tcPr?.shd) shd = s.tcPr.shd;
  }
  Object.assign(borders, t.props.borders ?? {});
  Object.assign(cellMar, t.props.cellMar ?? {});
  if (t.props.shd) shd = t.props.shd;
  return { borders, cellMar, shd, chain };
}

/** Grid column widths in px. */
function columns(t: Table, avail: number): number[] {
  let grid = t.grid.map((g) => g / 15);
  let sum = grid.reduce((a, b) => a + b, 0);
  if (!grid.length || sum <= 0) {
    let n = 0;
    for (const r of t.rows) n = Math.max(n, r.cells.reduce((a, c) => a + (c.props.gridSpan ?? 1), 0) + (r.props.gridBefore ?? 0));
    n = Math.max(1, n);
    const first = t.rows[0];
    grid = new Array<number>(n).fill(avail / n);
    if (first && first.cells.every((c) => c.props.w?.type === 'dxa' && c.props.w.w > 0) && first.cells.length === n) grid = first.cells.map((c) => c.props.w!.w / 15);
    sum = grid.reduce((a, b) => a + b, 0);
  }
  const tw = t.props.w;
  let target: number | undefined;
  if (tw?.type === 'pct' && tw.w > 0) target = (avail * tw.w) / 5000;
  else if (t.props.layout !== 'fixed' && sum > avail + 1) target = avail;
  if (target && sum > 0 && Math.abs(target - sum) > 0.5) grid = grid.map((g) => (g * target!) / sum);
  return grid;
}

interface TableCtx {
  t: Table;
  deps: TableDeps;
  sb: StyleBits;
  look: ReturnType<typeof parseLook>;
  colX: number[];
  nCols: number;
  nRows: number;
  headerRows: number;
  styleId: string | undefined;
  /** Conditional formats the table style defines (others cannot change anything). */
  defined: Set<string>;
}

/** Position-dependent bits of a row's formatting. */
function rowKey(c: TableCtx, r: number): number {
  const { look, defined } = c;
  const bodyRow = r - (look.firstRow ? c.headerRows || 1 : 0);
  let k = 0;
  if (r === 0) k |= 1;
  if (r === c.nRows - 1) k |= 2;
  if (r < c.headerRows) k |= 4;
  if (r < Math.max(1, c.headerRows)) k |= 8;
  if (bodyRow >= 0) k |= 16;
  if ((defined.has('band1Horz') || defined.has('band2Horz')) && bodyRow >= 0 && bodyRow % 2 === 1) k |= 32;
  return k;
}

function rowSig(row: TableRow): unknown[] {
  const sig: unknown[] = [row.props, row.cells.length];
  for (const cell of row.cells) {
    sig.push(cell, cell.props, cell.blocks.length);
    for (const b of cell.blocks) sig.push(b, 'rev' in b ? b.rev : 0);
  }
  return sig;
}

function sigValid(rb: RowBox, row: TableRow): boolean {
  const sig = rb.sig;
  if (sig[0] !== row.props || sig[1] !== row.cells.length) return false;
  let i = 2;
  for (const cell of row.cells) {
    if (sig[i] !== cell || sig[i + 1] !== cell.props || sig[i + 2] !== cell.blocks.length) return false;
    i += 3;
    for (const b of cell.blocks) {
      if (sig[i] !== b || sig[i + 1] !== ('rev' in b ? b.rev : 0)) return false;
      i += 2;
    }
  }
  return true;
}

function buildRow(c: TableCtx, r: number, active: Map<number, CellBox>, key: number): RowBox {
  const { t, deps, sb, look, colX, nCols, nRows, headerRows, styleId, defined } = c;
  const { doc } = deps;
  const tb = sb.borders;
  const row = t.rows[r];
  const cells: CellBox[] = [];
  let col = row.props.gridBefore ?? 0;
  let numbered = false;
  for (const cell of row.cells) {
    const cp = cell.props;
    const span = Math.max(1, cp.gridSpan ?? 1);
    const c0 = Math.min(col, nCols);
    const c1 = Math.min(col + span, nCols);
    const x = colX[c0];
    const w = Math.max(1, colX[c1] - colX[c0]);
    // Conditional formatting, lowest priority first (only the ones the style defines matter).
    const all = ['wholeTable'];
    const bodyRow = r - (look.firstRow ? headerRows || 1 : 0);
    if (!look.noVBand) all.push(col % 2 === 0 ? 'band1Vert' : 'band2Vert');
    if (!look.noHBand && bodyRow >= 0) all.push(bodyRow % 2 === 0 ? 'band1Horz' : 'band2Horz');
    if (look.firstColumn && c0 === 0) all.push('firstCol');
    if (look.lastColumn && c1 >= nCols) all.push('lastCol');
    if (look.firstRow && r < Math.max(1, headerRows)) all.push('firstRow');
    if (look.lastRow && r === nRows - 1) all.push('lastRow');
    const conds = all.filter((k) => k === 'wholeTable' || defined.has(k));
    let condShd: Shading | undefined;
    let condB: TableBorders = {};
    for (const k of conds) {
      for (const s of sb.chain) {
        const cond = s.conds?.find((x) => x.type === k);
        if (cond?.tcPr?.shd) condShd = cond.tcPr.shd;
        if (cond?.tcPr?.borders) condB = { ...condB, ...cond.tcPr.borders };
      }
    }
    const mar = { ...sb.cellMar, ...(cp.mar ?? {}) };
    const padL = px(mar.left, w) ?? DEFAULT_MAR / 15;
    const padR = px(mar.right, w) ?? DEFAULT_MAR / 15;
    const padT = px(mar.top, w) ?? 0;
    const padB = px(mar.bottom, w) ?? 0;
    const cb = { ...condB, ...(cp.borders ?? {}) };
    const top = borderSpec(doc, cb.top ?? (r === 0 ? tb.top : tb.insideH));
    const box: CellBox = {
      cell, col: c0, span, x, w, padT, padB, padL, padR,
      flow: { lines: [], decor: [], height: 0 },
      shd: shadingFill(doc.theme, cp.shd ?? condShd ?? sb.shd),
      top,
      top0: top,
      bottom: borderSpec(doc, cb.bottom ?? (r === nRows - 1 ? tb.bottom : tb.insideH)),
      left: borderSpec(doc, cb.left ?? (c0 === 0 ? tb.left : tb.insideV)),
      right: borderSpec(doc, cb.right ?? (c1 >= nCols ? tb.right : tb.insideV)),
      vMerge: cp.vMerge,
      rowSpan: 1,
      vAlign: cp.vAlign ?? 'top',
      need: 0,
    };
    if (cp.vMerge === 'continue') {
      const head = active.get(c0);
      if (head) {
        head.rowSpan++;
        box.shd = head.shd;
        box.top = box.top0 = null;
      }
    } else {
      const fl = deps.flow(cell, Math.max(1, w - padL - padR), styleId, conds);
      box.flow = fl;
      box.need = fl.height + padT + padB;
      for (const pl of fl.lines) if (pl.pl.label || pl.pl.rp.numId) numbered = true;
      if (cp.vMerge === 'restart') active.set(c0, box);
      else active.delete(c0);
    }
    cells.push(box);
    col += span;
  }
  // Columns not covered by this row end their merges.
  for (const k of [...active.keys()]) if (!cells.some((x) => x.col === k)) active.delete(k);
  let h = 0;
  for (const x of cells) if (x.vMerge !== 'continue' && !(x.vMerge === 'restart')) h = Math.max(h, x.need);
  for (const x of cells) if (x.vMerge === 'restart') h = Math.max(h, Math.min(x.need, x.padT + x.padB + firstLineHeight(x.flow)));
  if (cells.length === 0) h = 0;
  const rh = row.props.height;
  if (rh && rh.val > 0) {
    if (rh.rule === 'exact') h = rh.val / 15;
    else h = Math.max(h, rh.val / 15);
  }
  if (row.props.hidden) h = 0;
  for (let i = 1; i < cells.length; i++) cells[i].left = heavier(cells[i].left, cells[i - 1].right);
  return {
    row, cells, height: h, header: r < headerRows, cantSplit: !!row.props.cantSplit || rh?.rule === 'exact',
    sig: rowSig(row), key, numbered, listVersion: doc.listVersion, above: null,
  };
}

/**
 * Shared top edges against the row above (the heavier border wins). Fresh boxes are updated in place; a reused box
 * is immutable (pages may hold it), so a changed edge yields a copy. `above` is bookkeeping only.
 */
function resolveTops(rb: RowBox, above: RowBox | null, fresh: boolean): RowBox {
  const tops = rb.cells.map((c) => {
    if (c.vMerge === 'continue') return c.top;
    if (!above) return c.top0;
    const a = above.cells.find((x) => x.col <= c.col && x.col + x.span > c.col);
    return a ? heavier(c.top0, a.bottom) : c.top0;
  });
  const src = above ? above.cells : null;
  if (fresh || tops.every((tp, i) => tp === rb.cells[i].top)) {
    rb.cells.forEach((c, i) => (c.top = tops[i]));
    rb.above = src;
    return rb;
  }
  return { ...rb, above: src, cells: rb.cells.map((c, i) => ({ ...c, top: tops[i] })) };
}

/**
 * Lay out a table. With `prev` (the table's previous layout), rows whose content, props and position-dependent
 * formatting are unchanged keep their row boxes: typing in one cell of a 4000-row table re-lays out one row.
 */
export function layoutTable(t: Table, avail: number, deps: TableDeps, gen: number, prev?: TableLayout | null): TableLayout {
  const { doc, resolver } = deps;
  const sb = styleBits(resolver, t);
  const look = parseLook(t.props.look);
  const grid = columns(t, avail);
  const colX = [0];
  for (const g of grid) colX.push(colX[colX.length - 1] + g);
  const width = colX[colX.length - 1];
  const nRows = t.rows.length;
  let headerRows = 0;
  while (headerRows < nRows && t.rows[headerRows].props.header) headerRows++;
  let vmerge = false;
  for (const row of t.rows) {
    for (const cell of row.cells) if (cell.props.vMerge) vmerge = true;
    if (vmerge) break;
  }
  const defined = new Set<string>();
  for (const s of sb.chain) for (const k of s.conds ?? []) defined.add(k.type);
  const ctx: TableCtx = { t, deps, sb, look, colX, nCols: grid.length, nRows, headerRows, styleId: t.props.style ?? resolver.defaultTableStyle(), defined };

  const reuse = !!prev && !vmerge && !prev.vmerge && prev.gen === gen && prev.avail === avail && prev.table === t && prev.props === t.props && prev.grid === t.grid && prev.headerRows === headerRows;
  const prevRows = reuse ? prev!.rows : [];
  let byRow: Map<TableRow, RowBox> | null = null;
  const rows: RowBox[] = [];
  const fresh = new Set<RowBox>();
  const active = new Map<number, CellBox>();
  for (let r = 0; r < nRows; r++) {
    const row = t.rows[r];
    const key = rowKey(ctx, r);
    let rb: RowBox | undefined;
    if (reuse) {
      rb = prevRows[r]?.row === row ? prevRows[r] : (byRow ??= new Map(prevRows.map((x) => [x.row, x]))).get(row);
      if (rb && (rb.key !== key || (rb.numbered && rb.listVersion !== doc.listVersion) || !sigValid(rb, row))) rb = undefined;
    }
    if (!rb) {
      rb = buildRow(ctx, r, active, key);
      fresh.add(rb);
    }
    rows.push(rb);
  }
  if (vmerge) applyVerticalMerges(rows);
  for (let r = 0; r < rows.length; r++) {
    const above = r > 0 ? rows[r - 1] : null;
    const rb = rows[r];
    if (fresh.has(rb)) resolveTops(rb, above, true);
    else if (rb.above !== (above ? above.cells : null)) rows[r] = resolveTops(rb, above, false);
  }

  const ind = px(t.props.ind, avail) ?? 0;
  let x = ind;
  const jc = t.props.jc;
  if (jc === 'center') x = (avail - width) / 2;
  else if (jc === 'right' || jc === 'end') x = avail - width;
  return { table: t, rev: t.rev, avail, gen, listVersion: doc.listVersion, props: t.props, grid: t.grid, vmerge, x, w: width, rows, headerRows };
}

/** Vertical merges: the merged cell's content must fit in the spanned rows (the last one grows). */
function applyVerticalMerges(rows: RowBox[]): void {
  for (let r = 0; r < rows.length; r++) {
    for (const c of rows[r].cells) {
      if (c.vMerge !== 'restart' || c.rowSpan <= 1) continue;
      let have = 0;
      const end = Math.min(rows.length, r + c.rowSpan);
      for (let k = r; k < end; k++) have += rows[k].height;
      if (c.need > have) rows[end - 1].height += c.need - have;
      // Bottom border of the merged block comes from the last continued cell.
      if (end - 1 > r && rows[end - 1].cells.some((x) => x.col === c.col)) c.bottom = null;
    }
  }
}

function firstLineHeight(f: Flow): number {
  const l = f.lines[0];
  return l ? l.y + l.line.height : f.height;
}
