/**
 * Structural edits with undo: insert/delete rows and columns (cells, props, merges, links, formulas
 * all shift; formula references are rewritten by the engine), hide/unhide, freeze panes, and sheet
 * operations (add, rename, delete, move, duplicate).
 */
import {
  MAX_COL, MAX_ROW, Sheet, shiftSheet, sheetNameError, type Axis, type Range, type AutoFilter, type Hyperlink, type Comment,
  type ConditionalFormat, type DataValidation, type ColProps, type RowProps, type DefinedName,
} from '../model';
import type { FormulaEdit } from '../../formula/engine';
import { shiftFormula } from '../../formula/rewrite';
import { axisExtra, type EditContext, type Ops } from './ops';
import { restoreDrawings, shiftDrawings, type DrawingBackup } from '../drawing/shift';
import { restore, snapshot, forEachSnapCell, type CellSnapshot } from './snapshot';

interface StructState {
  rows: [number, RowProps][];
  cols: [number, ColProps][];
  merges: Range[];
  hyperlinks: Hyperlink[];
  comments: Comment[];
  cf: ConditionalFormat[];
  dv: DataValidation[];
  autoFilter: AutoFilter | null;
}

function saveStruct(s: Sheet): StructState {
  return {
    rows: s.rows.entries(),
    cols: s.cols.entries(),
    merges: [...s.merges.all],
    hyperlinks: s.hyperlinks,
    comments: s.comments,
    cf: s.conditionalFormats,
    dv: s.dataValidations,
    autoFilter: s.autoFilter,
  };
}

function loadStruct(s: Sheet, st: StructState): void {
  s.rows.restore(st.rows);
  s.cols.restore(st.cols);
  s.merges.setAll(st.merges);
  s.hyperlinks = st.hyperlinks;
  s.comments = st.comments;
  s.conditionalFormats = st.cf;
  s.dataValidations = st.dv;
  s.autoFilter = st.autoFilter;
}

interface ShiftRecord {
  struct: StructState;
  deleted: CellSnapshot | null;
  /** Formula texts before the shift, at their pre-shift address. */
  old: { sheet: string; row: number; col: number; text: string }[];
  /** Defined names before the shift, when the shift changed any. */
  names: DefinedName[] | null;
  /** Drawing / chart parts before the shift. */
  drawings: DrawingBackup;
}

export class StructureOps {
  constructor(private ctx: EditContext, private ops: Ops, private onSheetsChanged: () => void) {}

  // ----- rows / columns ----------------------------------------------------------------------

  insert(axis: Axis, at: number, count: number): boolean {
    return this.shift(axis, at, count, axis === 'row' ? 'Insert rows' : 'Insert columns');
  }

  remove(axis: Axis, at: number, count: number): boolean {
    return this.shift(axis, at, -count, axis === 'row' ? 'Delete rows' : 'Delete columns');
  }

  private shift(axis: Axis, at: number, count: number, label: string): boolean {
    const ctx = this.ctx;
    if (!ctx.canEdit() || count === 0) return false;
    const sheet = ctx.view.sheet;
    const max = axis === 'row' ? MAX_ROW : MAX_COL;
    if (count > 0) {
      const used = axis === 'row' ? sheet.cells.maxRow : sheet.cells.maxCol;
      if (used + count > max) {
        ctx.message('Cannot insert: cells would be pushed off the end of the sheet.');
        return false;
      }
    }
    const sel = ctx.view.selection;
    let rec = this.doShift(sheet, axis, at, count);
    ctx.undo.push({
      label,
      undo: () => {
        ctx.showSheet(sheet);
        this.undoShift(sheet, axis, at, count, rec);
        ctx.view.setSelection(sel);
        ctx.changed();
      },
      redo: () => {
        ctx.showSheet(sheet);
        rec = this.doShift(sheet, axis, at, count);
        ctx.view.setSelection(sel);
        ctx.changed();
      },
    });
    ctx.changed();
    return true;
  }

  private doShift(sheet: Sheet, axis: Axis, at: number, count: number): ShiftRecord {
    const calc = this.ctx.calc;
    const wb = this.ctx.wb;
    const struct = saveStruct(sheet);
    const del = -count;
    const deleted = count < 0
      ? snapshot(sheet, axis === 'row' ? { r1: at, c1: 0, r2: at + del - 1, c2: MAX_COL } : { r1: 0, c1: at, r2: MAX_ROW, c2: at + del - 1 })
      : null;
    const edits = calc.shift(sheet, axis, at, count);
    const old = edits.map((e) => ({ sheet: e.from.sheet, row: e.from.row, col: e.from.col, text: wb.getSheet(e.from.sheet)?.getFormula(e.from.row, e.from.col) ?? '' }));
    shiftSheet(sheet, axis, at, count);
    shiftRuleFormulas(sheet, axis, at, count);
    if (count > 0 && at > 0) inheritFormats(sheet, axis, at, count);
    this.applyEdits(edits);
    const names = shiftDefinedNames(wb, sheet, axis, at, count);
    const drawings = shiftDrawings(wb, sheet, axis, at, count);
    calc.recalc();
    if (names) calc.namesChanged();
    this.ctx.view.invalidateLayout();
    return { struct, deleted, old, names, drawings };
  }

  private undoShift(sheet: Sheet, axis: Axis, at: number, count: number, rec: ShiftRecord): void {
    const calc = this.ctx.calc;
    const wb = this.ctx.wb;
    const inverse = calc.shift(sheet, axis, at, -count);
    shiftSheet(sheet, axis, at, -count);
    this.applyEdits(inverse);
    calc.begin();
    if (rec.deleted) {
      restore(sheet, rec.deleted);
      forEachSnapCell(rec.deleted, (r, c) => calc.cellChanged(sheet, r, c));
    }
    loadStruct(sheet, rec.struct);
    for (const o of rec.old) {
      const s = wb.getSheet(o.sheet);
      if (!s) continue;
      s.setFormula(o.row, o.col, o.text, s.getValue(o.row, o.col));
      calc.cellChanged(s, o.row, o.col);
    }
    calc.end();
    calc.recalc();
    restoreDrawings(wb, rec.drawings);
    if (rec.names) {
      wb.definedNames = rec.names.map((d) => ({ ...d }));
      wb.structureDirty = true;
      calc.namesChanged();
    }
    sheet.touch();
    this.ctx.view.invalidateLayout();
  }

  private applyEdits(edits: FormulaEdit[]): void {
    const wb = this.ctx.wb;
    for (const e of edits) {
      const s = wb.getSheet(e.addr.sheet);
      if (s) s.setFormula(e.addr.row, e.addr.col, e.formula, s.getValue(e.addr.row, e.addr.col));
    }
  }

  // ----- hide / unhide -----------------------------------------------------------------------

  setHidden(axis: Axis, lo: number, hi: number, hidden: boolean): boolean {
    const sheet = this.ctx.view.sheet;
    const props = axis === 'row' ? sheet.rows : sheet.cols;
    if (hi - lo > 200000) hi = lo + 200000;
    return this.ops.region(sheet, [], { label: hidden ? 'Hide' : 'Unhide', values: false, layout: true, extra: [axisExtra(props as typeof sheet.rows, lo, hi)] }, () => {
      for (let i = lo; i <= hi; i++) {
        const p = props.get(i) as (RowProps & ColProps) | undefined;
        if (hidden) props.set(i, { hidden: true });
        else if (p?.hidden) {
          // Unhiding a zero-size row/col restores the default size.
          const z = axis === 'row' ? p.ht === 0 : p.width === 0;
          props.set(i, z ? { hidden: undefined, ht: undefined, width: undefined, customHeight: undefined, customWidth: undefined } : { hidden: undefined });
        }
      }
    });
  }

  // ----- freeze ------------------------------------------------------------------------------

  freeze(rows: number, cols: number): boolean {
    const ctx = this.ctx;
    if (!ctx.canEdit()) return false;
    const sheet = ctx.view.sheet;
    const v = sheet.view;
    const old = { r: v.frozenRows, c: v.frozenCols };
    const next = { r: rows, c: cols };
    const apply = (f: { r: number; c: number }): void => {
      ctx.showSheet(sheet);
      v.frozenRows = f.r;
      v.frozenCols = f.c;
      sheet.touch();
      ctx.view.invalidateLayout();
      ctx.changed();
    };
    apply(next);
    ctx.undo.push({ label: 'Freeze panes', undo: () => apply(old), redo: () => apply(next) });
    return true;
  }

  // ----- sheets ------------------------------------------------------------------------------

  private sheetCmd(label: string, run: () => void, back: () => void): boolean {
    const ctx = this.ctx;
    if (!ctx.canEdit()) return false;
    run();
    this.onSheetsChanged();
    ctx.undo.push({
      label,
      undo: () => {
        back();
        this.onSheetsChanged();
      },
      redo: () => {
        run();
        this.onSheetsChanged();
      },
    });
    ctx.changed();
    return true;
  }

  addSheet(index = this.ctx.wb.sheets.length): Sheet | null {
    const wb = this.ctx.wb;
    let sheet: Sheet | null = null;
    const ok = this.sheetCmd('Add sheet', () => {
      if (sheet) wb.insertSheet(sheet, index);
      else sheet = wb.addSheet(undefined, index);
      wb.activeSheet = index;
    }, () => {
      wb.removeSheet(wb.sheets.indexOf(sheet!));
    });
    return ok ? sheet : null;
  }

  /** Returns an English error message, or null on success. */
  renameSheet(index: number, name: string): string | null {
    const wb = this.ctx.wb;
    const sheet = wb.sheets[index];
    if (!sheet) return null;
    const oldName = sheet.name;
    name = name.trim();
    if (name === oldName) return null;
    const clash = wb.sheets.some((s, i) => i !== index && s.name.toLowerCase() === name.toLowerCase());
    if (clash) return 'A sheet with this name already exists.';
    const err = sheetNameError(name);
    if (err) return err;
    const rename = (from: string, to: string): void => {
      const edits = this.ctx.calc.renameSheet(from, to);
      wb.renameSheet(wb.sheets.indexOf(sheet), to);
      this.applyEdits(edits);
      for (const d of wb.definedNames) d.ref = renameInRef(d.ref, from, to);
    };
    this.sheetCmd('Rename sheet', () => rename(oldName, name), () => rename(name, oldName));
    return null;
  }

  deleteSheet(index: number): boolean {
    const wb = this.ctx.wb;
    const sheet = wb.sheets[index];
    if (!sheet) return false;
    if (wb.sheets.filter((s) => s.state === 'visible').length <= 1 && sheet.state === 'visible') {
      this.ctx.message('A workbook must contain at least one visible sheet.');
      return false;
    }
    const names = wb.definedNames.map((d) => ({ ...d }));
    const active = wb.activeSheet;
    return this.sheetCmd('Delete sheet', () => {
      wb.removeSheet(wb.sheets.indexOf(sheet));
      const next = Math.min(index, wb.sheets.length - 1);
      wb.activeSheet = nearestVisible(wb.sheets, next);
      this.ctx.calc.sheetsChanged();
    }, () => {
      wb.insertSheet(sheet, index);
      wb.definedNames = names.map((d) => ({ ...d }));
      wb.activeSheet = active;
      this.ctx.calc.sheetsChanged();
    });
  }

  moveSheet(from: number, to: number): boolean {
    const wb = this.ctx.wb;
    if (from === to || !wb.sheets[from] || to < 0 || to >= wb.sheets.length) return false;
    return this.sheetCmd('Move sheet', () => wb.moveSheet(from, to), () => wb.moveSheet(to, from));
  }

  duplicateSheet(index: number): Sheet | null {
    const wb = this.ctx.wb;
    const src = wb.getSheet(index);
    if (!src || src.kind !== 'worksheet') return null;
    let base = src.name.replace(/ \(\d+\)$/, '');
    if (base.length > 26) base = base.slice(0, 26);
    let n = 2;
    while (wb.sheets.some((s) => s.name.toLowerCase() === `${base} (${n})`.toLowerCase())) n++;
    const copy = cloneSheet(src, `${base} (${n})`);
    const ok = this.sheetCmd('Duplicate sheet', () => {
      wb.insertSheet(copy, index + 1);
      wb.activeSheet = index + 1;
      this.ctx.calc.sheetsChanged();
    }, () => {
      wb.removeSheet(wb.sheets.indexOf(copy));
      wb.activeSheet = index;
      this.ctx.calc.sheetsChanged();
    });
    return ok ? copy : null;
  }
}

/** Inserted rows/columns take the format of the row above / column to the left, like Excel. */
function inheritFormats(sheet: Sheet, axis: Axis, at: number, count: number): void {
  const src = at - 1;
  const n = Math.min(count, 10000);
  if (axis === 'row') {
    const cells: number[] = [];
    sheet.cells.forEachInRange(src, 0, src, MAX_COL, (_r, c, b, i) => {
      if (b.s && b.s[i]) cells.push(c, b.s[i]!);
    });
    for (let k = 0; k < cells.length; k += 2) for (let r = at; r < at + n; r++) sheet.cells.setStyle(r, cells[k]!, cells[k + 1]!);
    const p = sheet.rows.get(src);
    if (p && (p.customFormat || p.customHeight)) {
      for (let r = at; r < at + n; r++) sheet.rows.set(r, { s: p.s, customFormat: p.customFormat, ht: p.ht, customHeight: p.customHeight });
    }
  } else {
    const cells: number[] = [];
    sheet.cells.forEachInColumn(src, 0, MAX_ROW, (r, b, i) => {
      if (b.s && b.s[i]) cells.push(r, b.s[i]!);
    });
    for (let k = 0; k < cells.length; k += 2) for (let c = at; c < at + n; c++) sheet.cells.setStyle(cells[k]!, c, cells[k + 1]!);
    const p = sheet.cols.get(src);
    if (p && (p.style || p.customWidth)) for (let c = at; c < at + n; c++) sheet.cols.set(c, { style: p.style, width: p.width, customWidth: p.customWidth });
  }
}

function nearestVisible(sheets: Sheet[], i: number): number {
  for (let d = 0; d < sheets.length; d++) {
    if (sheets[i + d]?.state === 'visible') return i + d;
    if (sheets[i - d]?.state === 'visible') return i - d;
  }
  return 0;
}

function renameInRef(ref: string, from: string, to: string): string {
  const q = (n: string): string => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(n) ? n : `'${n.replace(/'/g, "''")}'`);
  const esc = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(^|[^A-Za-z0-9_.'])(?:${esc(from)}|'${esc(from.replace(/'/g, "''"))}')!`, 'gi');
  return ref.replace(re, (_m, pre: string) => `${pre}${q(to)}!`);
}

/** Elements that point at package relationships; a copy would reference the original's parts. */
const REL_ELEMENTS = new Set(['drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'tableParts']);

/** Deep copy of a worksheet under a new name (parts with relationships are not copied). */
export function cloneSheet(src: Sheet, name: string): Sheet {
  src.ensureLoaded();
  const s = new Sheet(name, src.ctx);
  s.kind = src.kind;
  s.tabColor = src.tabColor ? { ...src.tabColor } : undefined;
  s.defaultRowHeight = src.defaultRowHeight;
  s.defaultColWidth = src.defaultColWidth;
  s.formatPrAttrs = { ...src.formatPrAttrs };
  s.view = { ...src.view, extraAttrs: { ...src.view.extraAttrs, tabSelected: '0' } };
  delete s.view.extraAttrs['tabSelected'];
  s.rows.restore(src.rows.entries());
  s.cols.restore(src.cols.entries());
  s.merges.setAll([...src.merges.all]);
  const used = src.cells.maxRow >= 0 ? { r1: 0, c1: 0, r2: src.cells.maxRow, c2: src.cells.maxCol } : null;
  if (used) {
    const snap = snapshot(src, used);
    // Shared-formula followers are restored as plain formulas (groups belong to the source).
    snap.formulas = snap.formulas.map((f) => (f && 'follower' in f ? { text: f.text } : f ? { ...f, group: undefined } : f));
    restore(s, snap);
  }
  s.autoFilter = src.autoFilter ? { ...src.autoFilter } : null;
  s.conditionalFormats = structuredClone(src.conditionalFormats);
  s.dataValidations = structuredClone(src.dataValidations);
  s.dataValidationsAttrs = { ...src.dataValidationsAttrs };
  s.hyperlinks = src.hyperlinks.map((h) => ({ ...h, ref: { ...h.ref }, rId: undefined }));
  s.raw = src.raw.filter((r) => !REL_ELEMENTS.has(r.name));
  s.rootTag = src.rootTag;
  s.dirty = true;
  return s;
}

/**
 * Rewrite references inside conditional-format rule formulas and validation formulas of `sheet` for an
 * insert/delete (the arrays were already replaced by shiftSheet, so undo keeps the old objects).
 */
export function shiftRuleFormulas(sheet: Sheet, axis: Axis, at: number, count: number): void {
  const name = sheet.name;
  const fix = (f: string): string => shiftFormula(f, name, name, axis, at, count);
  sheet.conditionalFormats = sheet.conditionalFormats.map((cf) => {
    let changed = false;
    const rules = cf.rules.map((r) => {
      if (!r.formulas.length) return r;
      const formulas = r.formulas.map(fix);
      if (formulas.every((f, i) => f === r.formulas[i])) return r;
      changed = true;
      return { ...r, formulas, raw: r.raw ? replaceTagTexts(r.raw, 'formula', formulas) : undefined };
    });
    return changed ? { ...cf, rules } : cf;
  });
  sheet.dataValidations = sheet.dataValidations.map((dv) => {
    const f1 = dv.formula1 !== undefined ? fix(dv.formula1) : undefined;
    const f2 = dv.formula2 !== undefined ? fix(dv.formula2) : undefined;
    if (f1 === dv.formula1 && f2 === dv.formula2) return dv;
    let raw = dv.raw;
    if (raw && f1 !== undefined) raw = replaceTagTexts(raw, 'formula1', [f1]);
    if (raw && f2 !== undefined) raw = replaceTagTexts(raw, 'formula2', [f2]);
    return { ...dv, formula1: f1, formula2: f2, raw };
  });
}

/** Replace the text of the n-th <tag> elements of a raw XML snippet (keeps every other attribute/child). */
function replaceTagTexts(raw: string, tag: string, texts: string[]): string {
  let i = 0;
  const re = new RegExp(`(<(?:\\w+:)?${tag}(?:\\s[^>]*)?>)([\\s\\S]*?)(</(?:\\w+:)?${tag}>)`, 'g');
  return raw.replace(re, (m, open: string, _body: string, close: string) => {
    const t = texts[i++];
    return t === undefined ? m : open + t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') + close;
  });
}

/**
 * Rewrite defined names for an insert/delete on `sheet` (Rate = Data!$A$2 follows its cell; a deleted
 * target becomes #REF!). Returns the names before the change, or null when nothing changed.
 */
function shiftDefinedNames(wb: EditContext['wb'], sheet: Sheet, axis: Axis, at: number, count: number): DefinedName[] | null {
  const before = wb.definedNames.map((d) => ({ ...d }));
  let changed = false;
  for (const d of wb.definedNames) {
    const scope = d.localSheetId !== undefined ? (wb.sheets[d.localSheetId]?.name ?? '') : '';
    const next = shiftFormula(d.ref, scope, sheet.name, axis, at, count);
    if (next !== d.ref) {
      d.ref = next;
      changed = true;
    }
  }
  if (!changed) return null;
  wb.structureDirty = true;
  return before;
}
