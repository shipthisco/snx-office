/** Table editing commands: insert table, insert/delete rows and columns, delete table. */
import type { DocxDocument, ParaProps, Pos, Table, TableCell, TableRow } from './types';
import { Tx, emptyParagraph, type EditResult } from './edit';
import { getParagraph, getTable, locate, newId } from './document';
import { paragraphLength } from './inlines';
import { pageGeometry, sections } from './document';

/** Grid column where each cell of a row starts (accounts for gridBefore and gridSpan). */
export function cellGridStarts(row: TableRow): number[] {
  const out: number[] = [];
  let g = row.props.gridBefore ?? 0;
  for (const c of row.cells) {
    out.push(g);
    g += c.props.gridSpan ?? 1;
  }
  return out;
}

/** Index of the cell covering grid column `g` in a row, or -1. */
export function cellAtGrid(row: TableRow, g: number): number {
  const starts = cellGridStarts(row);
  for (let i = 0; i < row.cells.length; i++) if (g >= starts[i] && g < starts[i] + (row.cells[i].props.gridSpan ?? 1)) return i;
  return -1;
}

/** Locate the table cell (and its grid position) containing a paragraph, if any. */
export function cellOfParagraph(doc: DocxDocument, paraId: string): { table: Table; row: TableRow; rowIndex: number; cell: TableCell; cellIndex: number; gridCol: number } | null {
  const container = doc.index.parent.get(paraId);
  if (!container) return null;
  const entry = doc.index.cells.get(container.id);
  if (!entry) return null;
  const rowIndex = entry.table.rows.indexOf(entry.row);
  const cellIndex = entry.row.cells.indexOf(entry.cell);
  return { table: entry.table, row: entry.row, rowIndex, cell: entry.cell, cellIndex, gridCol: cellGridStarts(entry.row)[cellIndex] };
}

function firstParaProps(cell: TableCell | undefined): ParaProps {
  const p = cell?.blocks[0];
  return p && p.type === 'p' ? p.props : {};
}

/**
 * Insert a rows×cols table at the caret. Text width defaults to the section's text width. If the caret is inside
 * text, the paragraph is split and the table goes between the halves; at the start of a paragraph it goes before.
 */
export function insertTable(doc: DocxDocument, pos: Pos, rows: number, cols: number, opts: { width?: number; style?: string } = {}): EditResult {
  const tx = new Tx(doc);
  const p = getParagraph(doc, pos.para);
  let width = opts.width;
  if (!width) {
    const g = pageGeometry(sections(doc).at(-1)?.section ?? doc.finalSection);
    width = g.width - g.left - g.right;
  }
  const colW = Math.floor(width / Math.max(1, cols));
  const style = opts.style ?? (doc.styles.styles.has('TableGrid') ? 'TableGrid' : undefined);
  const table: Table = {
    type: 'tbl',
    id: newId('t'),
    props: {
      style,
      w: { w: 0, type: 'auto' },
      look: { firstRow: true, lastRow: false, firstColumn: true, lastColumn: false, noHBand: false, noVBand: true, val: '04A0' },
      ...(style ? {} : { borders: defaultBorders() }),
    },
    grid: new Array<number>(cols).fill(colW),
    rows: [],
    rev: 0,
  };
  for (let r = 0; r < rows; r++) {
    const row: TableRow = { id: newId('r'), props: {}, cells: [] };
    for (let c = 0; c < cols; c++) row.cells.push({ id: newId('c'), props: { w: { w: colW, type: 'dxa' } }, blocks: [emptyParagraph()] });
    table.rows.push(row);
  }
  const len = paragraphLength(p);
  let insertIndex: number;
  if (pos.offset > 0 && pos.offset < len) {
    tx.apply({ op: 'splitParagraph', para: p.id, offset: pos.offset, newId: newId('p') });
    insertIndex = locate(doc, p.id).index + 1;
  } else if (pos.offset >= len && len > 0) {
    insertIndex = locate(doc, p.id).index + 1;
    // a table must be followed by a paragraph: add one if the caret paragraph was last in its container
    const { container, index } = locate(doc, p.id);
    if (index === container.blocks.length - 1) {
      tx.apply({ op: 'insertBlocks', container: container.id, index: index + 1, blocks: [emptyParagraph({ styleId: p.props.styleId })] });
    }
  } else {
    insertIndex = locate(doc, p.id).index;
  }
  const { container } = locate(doc, p.id);
  tx.apply({ op: 'insertBlocks', container: container.id, index: insertIndex, blocks: [table] });
  const firstCellPara = table.rows[0].cells[0].blocks[0];
  return tx.done({ para: firstCellPara.id, offset: 0 });
}

function defaultBorders(): NonNullable<Table['props']['borders']> {
  const b = { val: 'single', sz: 4, space: 0, color: 'auto' };
  return { top: b, left: b, bottom: b, right: b, insideH: b, insideV: b };
}

/** Copy a row's structure with empty cells (vertical merges continue through the new row when inserted inside one). */
function blankRowLike(row: TableRow, continueMerge: boolean): TableRow {
  return {
    id: newId('r'),
    props: { ...row.props, header: undefined },
    cells: row.cells.map((c) => {
      const props = { ...c.props };
      if (props.vMerge) {
        if (continueMerge) props.vMerge = 'continue';
        else delete props.vMerge;
      }
      return { id: newId('c'), props, blocks: [emptyParagraph(firstParaProps(c))] };
    }),
    tblPrEx: row.tblPrEx,
  };
}

/** Insert a row above or below row `rowIndex`. */
export function insertRow(doc: DocxDocument, tableId: string, rowIndex: number, where: 'above' | 'below'): EditResult {
  const t = getTable(doc, tableId);
  const ref = t.rows[rowIndex];
  if (!ref) throw new Error('insertRow: no such row');
  const at = where === 'above' ? rowIndex : rowIndex + 1;
  const neighbour = t.rows[at];
  const inMerge = !!neighbour && neighbour.cells.some((c) => c.props.vMerge === 'continue');
  const row = blankRowLike(ref, inMerge);
  const rows = t.rows.slice();
  rows.splice(at, 0, row);
  const tx = new Tx(doc);
  tx.apply({ op: 'setTableRows', table: t.id, grid: t.grid, rows });
  return tx.done({ para: row.cells[0].blocks[0].id, offset: 0 });
}

/** Delete row `rowIndex`; deleting the last row deletes the table. */
export function deleteRow(doc: DocxDocument, tableId: string, rowIndex: number): EditResult {
  const t = getTable(doc, tableId);
  if (t.rows.length <= 1) return deleteTable(doc, tableId);
  const rows = t.rows.slice();
  const [removed] = rows.splice(rowIndex, 1);
  // If the removed row started a vertical merge, promote the next row's continuation to a restart.
  const next = rows[rowIndex];
  if (next && removed) {
    const starts = cellGridStarts(removed);
    const nStarts = cellGridStarts(next);
    let changed = false;
    const cells = next.cells.map((c, i) => {
      const k = starts.indexOf(nStarts[i]);
      if (k >= 0 && removed.cells[k].props.vMerge === 'restart' && c.props.vMerge === 'continue') {
        changed = true;
        return { ...c, props: { ...c.props, vMerge: 'restart' as const } };
      }
      return c;
    });
    if (changed) rows[rowIndex] = { ...next, cells };
  }
  const tx = new Tx(doc);
  tx.apply({ op: 'setTableRows', table: t.id, grid: t.grid, rows });
  const r = rows[Math.min(rowIndex, rows.length - 1)];
  return tx.done({ para: r.cells[0].blocks[0].id, offset: 0 });
}

/** Insert a grid column left or right of grid column `gridCol`. Spanning cells widen instead of splitting. */
export function insertColumn(doc: DocxDocument, tableId: string, gridCol: number, where: 'left' | 'right'): EditResult {
  const t = getTable(doc, tableId);
  const k = where === 'left' ? gridCol : gridCol + 1;
  const width = t.grid[Math.min(gridCol, t.grid.length - 1)] ?? 1440;
  const grid = t.grid.slice();
  grid.splice(k, 0, width);
  let caret: Pos | undefined;
  const rows = t.rows.map((row) => {
    const starts = cellGridStarts(row);
    const cells = row.cells.slice();
    let done = false;
    for (let i = 0; i < cells.length; i++) {
      const span = cells[i].props.gridSpan ?? 1;
      if (starts[i] < k && k < starts[i] + span) {
        cells[i] = { ...cells[i], props: { ...cells[i].props, gridSpan: span + 1 } };
        done = true;
        break;
      }
    }
    if (!done) {
      let i = starts.findIndex((s) => s >= k);
      if (i < 0) i = cells.length;
      const ref = cells[Math.min(i, cells.length - 1)] ?? cells[i - 1];
      const props = { ...(ref?.props ?? {}), w: { w: width, type: 'dxa' as const } };
      delete props.gridSpan;
      delete props.vMerge;
      delete props.hMerge;
      const cell: TableCell = { id: newId('c'), props, blocks: [emptyParagraph(firstParaProps(ref))] };
      cells.splice(i, 0, cell);
      if (!caret) caret = { para: cell.blocks[0].id, offset: 0 };
    }
    return { ...row, cells };
  });
  const tx = new Tx(doc);
  tx.apply({ op: 'setTableRows', table: t.id, grid, rows });
  return tx.done(caret);
}

/** Delete grid column `gridCol`. Spanning cells narrow; rows that lose their last cell are removed. */
export function deleteColumn(doc: DocxDocument, tableId: string, gridCol: number): EditResult {
  const t = getTable(doc, tableId);
  if (t.grid.length <= 1) return deleteTable(doc, tableId);
  const grid = t.grid.slice();
  grid.splice(gridCol, 1);
  const rows: TableRow[] = [];
  for (const row of t.rows) {
    const i = cellAtGrid(row, gridCol);
    if (i < 0) {
      rows.push(row);
      continue;
    }
    const cells = row.cells.slice();
    const span = cells[i].props.gridSpan ?? 1;
    if (span > 1) cells[i] = { ...cells[i], props: { ...cells[i].props, gridSpan: span - 1 === 1 ? undefined : span - 1 } };
    else cells.splice(i, 1);
    if (cells.length) rows.push({ ...row, cells });
  }
  if (!rows.length) return deleteTable(doc, tableId);
  const tx = new Tx(doc);
  tx.apply({ op: 'setTableRows', table: t.id, grid, rows });
  const r0 = rows[0];
  const ci = Math.max(0, Math.min(cellAtGrid(r0, Math.min(gridCol, grid.length - 1)), r0.cells.length - 1));
  return tx.done({ para: r0.cells[ci].blocks[0].id, offset: 0 });
}

/** Remove a whole table; the caret goes to the following paragraph. */
export function deleteTable(doc: DocxDocument, tableId: string): EditResult {
  const { container, index } = locate(doc, tableId);
  const tx = new Tx(doc);
  tx.apply({ op: 'removeBlocks', container: container.id, index, count: 1 });
  const after = container.blocks[index] ?? container.blocks[index - 1];
  return tx.done(after && after.type === 'p' ? { para: after.id, offset: 0 } : undefined);
}

/** Merge horizontally adjacent cells [fromCell, toCell] of one row into the first (content concatenated). */
export function mergeCellsInRow(doc: DocxDocument, tableId: string, rowIndex: number, fromCell: number, toCell: number): EditResult {
  const t = getTable(doc, tableId);
  const row = t.rows[rowIndex];
  const tx = new Tx(doc);
  if (!row || toCell <= fromCell) return tx.done();
  const cells = row.cells.slice();
  const group = cells.slice(fromCell, toCell + 1);
  const span = group.reduce((n, c) => n + (c.props.gridSpan ?? 1), 0);
  const blocks = group.flatMap((c) => c.blocks.filter((b) => !(b.type === 'p' && b.inlines.length === 0 && c !== group[0])));
  const merged: TableCell = { ...group[0], props: { ...group[0].props, gridSpan: span }, blocks: blocks.length ? blocks : [emptyParagraph()] };
  cells.splice(fromCell, group.length, merged);
  const rows = t.rows.slice();
  rows[rowIndex] = { ...row, cells };
  tx.apply({ op: 'setTableRows', table: t.id, grid: t.grid, rows });
  return tx.done();
}
