/**
 * Primitive, serialisable, reversible model operations. This is the ONLY place the document tree is mutated.
 *
 * applyOp(doc, op) mutates the document and returns the inverse op plus a Change describing what was touched
 * (for incremental layout). Applying the inverse returns the original op again, so undo/redo is just
 * `ops = applyOps(doc, ops).inverse` back and forth (see makeUndoCommand in ./edit).
 *
 * Paragraph/Table objects are mutable containers (their fields are replaced); the values stored in them
 * (props, inline arrays, inline objects) are never mutated in place.
 */
import type {
  Block, CellProps, Container, DocxDocument, Inline, ParaProps, Paragraph, RowProps, RunProps, Section, Table, TableProps, TableRow,
} from './types';
import { applyPatch, inversePatch, type Patch } from './props';
import { insertInlinesAt, insertTextAt, paragraphLength, removeRange, splitInlines, normalizeInlines } from './inlines';
import { getContainer, getParagraph, getTable, locate, registerBlocks, registerRow, topLevel } from './document';

export type Op =
  | { op: 'insertText'; para: string; offset: number; text: string; props?: RunProps }
  | { op: 'insertInlines'; para: string; offset: number; inlines: Inline[] }
  | { op: 'removeRange'; para: string; from: number; to: number }
  | { op: 'setInlines'; para: string; inlines: Inline[] }
  | { op: 'setParaProps'; para: string; patch: Patch<ParaProps> }
  | {
      op: 'splitParagraph';
      para: string;
      offset: number;
      newId: string;
      /** Props of the new (second) paragraph; default: a copy of the first's. */
      newProps?: ParaProps;
      newAttrs?: string;
      /** Section left on the first paragraph (the original section moves to the second). */
      firstSection?: Section | null;
      /** The content of both, as it was before the merge that this takes back. */
      inlines?: [Inline[], Inline[]];
    }
  /** `inlines`: the content as it was before the split that this takes back. */
  | { op: 'mergeParagraph'; para: string; inlines?: Inline[] }
  | { op: 'insertBlocks'; container: string; index: number; blocks: Block[] }
  | { op: 'removeBlocks'; container: string; index: number; count: number }
  | { op: 'setTableProps'; table: string; patch: Patch<TableProps> }
  | { op: 'setRowProps'; row: string; patch: Patch<RowProps> }
  | { op: 'setCellProps'; cell: string; patch: Patch<CellProps> }
  | { op: 'setTableRows'; table: string; grid: number[]; rows: TableRow[] }
  | { op: 'setSection'; para: string | null; section: Section | null };

export type ChangeKind = 'text' | 'paraProps' | 'structure' | 'table' | 'section';

export interface Change {
  kind: ChangeKind;
  /** Ids of the blocks touched (paragraphs, tables); for 'structure' also inserted/removed block ids. */
  ids: string[];
  /** Root container (body = main part path, or header/footer part path) and top-level index of the first touched block. */
  root: string;
  topIndex: number;
}

export interface Applied {
  inverse: Op;
  change: Change;
}

let revSeq = 0;
/** Bump a block's revision. Revisions are globally unique so (id, rev) never repeats after undo. */
export function touch(b: { rev: number }): void {
  b.rev = ++revSeq;
}
export function nextRev(): number {
  return ++revSeq;
}

/** Bump the revision of every block enclosing `id` (table, wrapper), so (id, rev) caches see nested edits. */
function touchAncestors(doc: DocxDocument, id: string): void {
  const ix = doc.index;
  for (let guard = 0; guard < 64; guard++) {
    const c = ix.parent.get(id);
    if (!c || c === doc.body || doc.headerFooters.has(c.id)) return;
    const owner = ix.owner.get(c.id);
    const b = owner ? ix.blocks.get(owner) : undefined;
    if (!b || !owner) return;
    touch(b);
    id = owner;
  }
}

function change(doc: DocxDocument, kind: ChangeKind, ids: string[], anchorId: string): Change {
  doc.version++;
  touchAncestors(doc, anchorId);
  if (kind !== 'text') doc.listVersion++;
  let root = doc.mainPart;
  let topIndex = 0;
  const ix = doc.index;
  if (ix.blocks.has(anchorId) || ix.parent.has(anchorId)) {
    try {
      const t = topLevel(doc, anchorId);
      root = t.root === doc.body ? doc.mainPart : t.root.id;
      topIndex = Math.max(0, t.index);
    } catch {
      /* detached */
    }
  }
  doc.dirtyParts.add(root);
  return { kind, ids, root, topIndex };
}

function containerChange(doc: DocxDocument, c: Container, index: number, ids: string[]): Change {
  // anchor on the container's owner block (cell → table, wrapper → itself) or on a sibling for root containers
  const ownerId = doc.index.owner.get(c.id);
  if (c === doc.body || doc.headerFooters.has(c.id)) {
    doc.version++;
    doc.listVersion++;
    const root = c === doc.body ? doc.mainPart : c.id;
    doc.dirtyParts.add(root);
    return { kind: 'structure', ids, root, topIndex: index };
  }
  const ch = change(doc, 'structure', ids, ownerId ?? c.id);
  const owner = ownerId ? doc.index.blocks.get(ownerId) : undefined;
  if (owner && 'rev' in owner) touch(owner);
  return ch;
}

function unregister(doc: DocxDocument, blocks: Block[]): void {
  const ix = doc.index;
  for (const b of blocks) {
    ix.blocks.delete(b.id);
    ix.parent.delete(b.id);
    if (b.type === 'tbl') unregisterRows(doc, b.rows);
    else if (b.type === 'wrap') {
      ix.containers.delete(b.id);
      ix.owner.delete(b.id);
      unregister(doc, b.blocks);
    }
  }
}

function unregisterRows(doc: DocxDocument, rows: TableRow[]): void {
  const ix = doc.index;
  for (const r of rows) {
    ix.rows.delete(r.id);
    for (const c of r.cells) {
      ix.cells.delete(c.id);
      ix.containers.delete(c.id);
      ix.owner.delete(c.id);
      unregister(doc, c.blocks);
    }
  }
}

function setParaInlines(p: Paragraph, inlines: Inline[]): void {
  p.inlines = inlines;
  touch(p);
}

export function applyOp(doc: DocxDocument, op: Op): Applied {
  switch (op.op) {
    case 'insertText': {
      const p = getParagraph(doc, op.para);
      setParaInlines(p, insertTextAt(p.inlines, op.offset, op.text, op.props));
      return { inverse: { op: 'removeRange', para: p.id, from: op.offset, to: op.offset + op.text.length }, change: change(doc, 'text', [p.id], p.id) };
    }
    case 'insertInlines': {
      // Not taken back by removeRange: a link or tracked change that was cut to insert something would stay in two pieces.
      const inlines = insertInlinesAt(getParagraph(doc, op.para).inlines, op.offset, op.inlines);
      return applyOp(doc, { op: 'setInlines', para: op.para, inlines });
    }
    case 'removeRange': {
      const p = getParagraph(doc, op.para);
      const { result, removed } = removeRange(p.inlines, op.from, op.to);
      setParaInlines(p, result);
      return { inverse: { op: 'insertInlines', para: p.id, offset: op.from, inlines: removed }, change: change(doc, 'text', [p.id], p.id) };
    }
    case 'setInlines': {
      const p = getParagraph(doc, op.para);
      const old = p.inlines;
      setParaInlines(p, op.inlines);
      return { inverse: { op: 'setInlines', para: p.id, inlines: old }, change: change(doc, 'text', [p.id], p.id) };
    }
    case 'setParaProps': {
      const p = getParagraph(doc, op.para);
      const inv = inversePatch(p.props, op.patch);
      p.props = applyPatch(p.props, op.patch);
      touch(p);
      return { inverse: { op: 'setParaProps', para: p.id, patch: inv }, change: change(doc, 'paraProps', [p.id], p.id) };
    }
    case 'splitParagraph': {
      const p = getParagraph(doc, op.para);
      const { container, index } = locate(doc, p.id);
      const old = p.inlines;
      const [left, right] = op.inlines ?? splitInlines(old, op.offset).map(normalizeInlines);
      const np: Paragraph = {
        type: 'p',
        id: op.newId,
        props: op.newProps ?? p.props,
        inlines: right,
        attrs: op.newAttrs,
        rev: nextRev(),
      };
      if (p.section) np.section = p.section;
      if (op.firstSection) p.section = op.firstSection;
      else delete p.section;
      setParaInlines(p, left);
      container.blocks.splice(index + 1, 0, np);
      registerBlocks(doc.index, container, [np]);
      return { inverse: { op: 'mergeParagraph', para: p.id, inlines: old }, change: change(doc, 'structure', [p.id, np.id], p.id) };
    }
    case 'mergeParagraph': {
      const p = getParagraph(doc, op.para);
      const { container, index } = locate(doc, p.id);
      const next = container.blocks[index + 1];
      if (!next || next.type !== 'p') throw new Error('mergeParagraph: next block is not a paragraph');
      const offset = paragraphLength(p);
      const inverse: Op = {
        op: 'splitParagraph',
        para: p.id,
        offset,
        newId: next.id,
        newProps: next.props,
        newAttrs: next.attrs,
        firstSection: p.section ?? null,
        inlines: [p.inlines, next.inlines],
      };
      setParaInlines(p, op.inlines ?? normalizeInlines([...p.inlines, ...next.inlines]));
      if (next.section) p.section = next.section;
      else delete p.section;
      container.blocks.splice(index + 1, 1);
      unregister(doc, [next]);
      return { inverse, change: change(doc, 'structure', [p.id, next.id], p.id) };
    }
    case 'insertBlocks': {
      const c = getContainer(doc, op.container);
      c.blocks.splice(op.index, 0, ...op.blocks);
      registerBlocks(doc.index, c, op.blocks);
      for (const b of op.blocks) touch(b);
      return {
        inverse: { op: 'removeBlocks', container: c.id, index: op.index, count: op.blocks.length },
        change: containerChange(doc, c, op.index, op.blocks.map((b) => b.id)),
      };
    }
    case 'removeBlocks': {
      const c = getContainer(doc, op.container);
      const removed = c.blocks.splice(op.index, op.count);
      unregister(doc, removed);
      return {
        inverse: { op: 'insertBlocks', container: c.id, index: op.index, blocks: removed },
        change: containerChange(doc, c, op.index, removed.map((b) => b.id)),
      };
    }
    case 'setTableProps': {
      const t = getTable(doc, op.table);
      const inv = inversePatch(t.props, op.patch);
      t.props = applyPatch(t.props, op.patch);
      touch(t);
      return { inverse: { op: 'setTableProps', table: t.id, patch: inv }, change: change(doc, 'table', [t.id], t.id) };
    }
    case 'setRowProps': {
      const entry = doc.index.rows.get(op.row);
      if (!entry) throw new Error(`No row ${op.row}`);
      const inv = inversePatch(entry.row.props, op.patch);
      entry.row.props = applyPatch(entry.row.props, op.patch);
      touch(entry.table);
      return { inverse: { op: 'setRowProps', row: op.row, patch: inv }, change: change(doc, 'table', [entry.table.id], entry.table.id) };
    }
    case 'setCellProps': {
      const entry = doc.index.cells.get(op.cell);
      if (!entry) throw new Error(`No cell ${op.cell}`);
      const inv = inversePatch(entry.cell.props, op.patch);
      entry.cell.props = applyPatch(entry.cell.props, op.patch);
      touch(entry.table);
      return { inverse: { op: 'setCellProps', cell: op.cell, patch: inv }, change: change(doc, 'table', [entry.table.id], entry.table.id) };
    }
    case 'setTableRows': {
      const t = getTable(doc, op.table);
      const inverse: Op = { op: 'setTableRows', table: t.id, grid: t.grid, rows: t.rows };
      replaceRows(doc, t, op.rows);
      t.grid = op.grid;
      touch(t);
      return { inverse, change: change(doc, 'table', [t.id], t.id) };
    }
    case 'setSection': {
      if (op.para === null) {
        const old = doc.finalSection;
        if (!op.section) throw new Error('The final section cannot be removed');
        doc.finalSection = op.section;
        return { inverse: { op: 'setSection', para: null, section: old }, change: change(doc, 'section', [], doc.body.blocks[0]?.id ?? '') };
      }
      const p = getParagraph(doc, op.para);
      const old = p.section ?? null;
      if (op.section) p.section = op.section;
      else delete p.section;
      touch(p);
      return { inverse: { op: 'setSection', para: p.id, section: old }, change: change(doc, 'section', [p.id], p.id) };
    }
  }
}

/** Swap a table's rows, keeping the index in sync (cells that disappeared are unregistered). */
function replaceRows(doc: DocxDocument, t: Table, rows: TableRow[]): void {
  const keep = new Set<string>();
  for (const r of rows) for (const c of r.cells) keep.add(c.id);
  const gone: TableRow[] = [];
  for (const r of t.rows) {
    const cells = r.cells.filter((c) => !keep.has(c.id));
    doc.index.rows.delete(r.id);
    if (cells.length) gone.push({ ...r, cells });
  }
  unregisterRows(doc, gone);
  t.rows = rows;
  for (const r of rows) registerRow(doc.index, t, r);
}

export interface AppliedBatch {
  /** Inverse ops, already in the order they must be applied. */
  inverse: Op[];
  changes: Change[];
}

/** Apply ops in order; returns the inverse sequence (reversed) and all changes. */
export function applyOps(doc: DocxDocument, ops: Op[]): AppliedBatch {
  const inverse: Op[] = [];
  const changes: Change[] = [];
  for (const op of ops) {
    const r = applyOp(doc, op);
    inverse.push(r.inverse);
    changes.push(r.change);
  }
  inverse.reverse();
  return { inverse, changes };
}

/** Earliest top-level index touched in the body by a set of changes (for restarting layout), or -1. */
export function earliestBodyIndex(doc: DocxDocument, changes: Change[]): number {
  let min = -1;
  for (const c of changes) if (c.root === doc.mainPart && (min < 0 || c.topIndex < min)) min = c.topIndex;
  return min;
}
