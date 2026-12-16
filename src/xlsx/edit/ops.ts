/**
 * Undoable model mutations. Every user action goes through `region()`: it snapshots the cells of the
 * ranges it will touch (sparse: only existing cells), runs the mutation, snapshots again and pushes one
 * undo command that swaps the snapshots. Only the touched cells are reported to the formula engine and
 * only the touched ranges are invalidated in the view, so an edit costs what it changes, not the sheet.
 */
import type { UndoManager } from '../../core/undo';
import {
  MAX_COL, MAX_ROW, translateFormula, type AxisProps, type BorderEdge, type ColProps, type Range, type RowProps,
  type Sheet, type StylePatch, type Workbook,
} from '../model';
import type { SheetView } from '../view/sheetView';
import type { Selection } from '../view/selection';
import { autofitSize } from '../view/interact';
import { fitRows } from '../view/autofit';
import { pxToPt } from '../view/axis';
import type { CalcBridge } from './calc';
import { restore, snapshot, forEachSnapCell, type CellSnapshot } from './snapshot';
import { parseInput, type ParsedInput } from './input';
import { borderPatch, deriver, withQuotePrefix, type BorderPreset } from './formats';
import { tokenize } from '../../formula/tokenizer';

export interface EditContext {
  readonly wb: Workbook;
  readonly view: SheetView;
  readonly undo: UndoManager;
  readonly calc: CalcBridge;
  canEdit(): boolean;
  /** A mutation happened: mark dirty, emit change, refresh chrome. */
  changed(): void;
  /** Make `sheet` the visible sheet (undo of an edit on another sheet). */
  showSheet(sheet: Sheet): void;
  /** Show a short message to the user (English, translated by the callee). */
  message(text: string): void;
}

/** Extra state saved with a region edit (row/col props, merges, autofilter...). */
export interface Extra {
  save(): unknown;
  load(state: unknown): void;
}

export interface RegionOptions {
  label: string;
  mergeKey?: string;
  /** Values/formulas may change (notify the formula engine). Default true. */
  values?: boolean;
  /** Row heights / col widths / merges / hidden state may change. */
  layout?: boolean;
  extra?: Extra[];
  /** Selection to show after the edit (and on redo). */
  selectAfter?: Selection;
}

/** Cap for rectangular (non whole-row/col) formatting of empty cells. */
const MAX_FILL_AREA = 4_000_000;
/** Rows auto-fitted after a font/wrap change. */
const MAX_FIT_ROWS = 2000;

export function axisExtra<T extends object>(props: AxisProps<T>, lo = 0, hi = Number.MAX_SAFE_INTEGER): Extra {
  return {
    save: () => props.entries(lo, hi),
    load: (s) => props.restore(s as [number, T][], lo, hi),
  };
}

export function mergesExtra(sheet: Sheet): Extra {
  return {
    save: () => [...sheet.merges.all].map((m) => ({ ...m })),
    load: (s) => sheet.merges.setAll(s as Range[]),
  };
}

export function clampRange(r: Range, _sheet?: Sheet): Range {
  return { r1: Math.max(0, r.r1), c1: Math.max(0, r.c1), r2: Math.min(r.r2, MAX_ROW), c2: Math.min(r.c2, MAX_COL) };
}

export function isWholeCol(r: Range): boolean {
  return r.r1 === 0 && r.r2 >= MAX_ROW;
}
export function isWholeRow(r: Range): boolean {
  return r.c1 === 0 && r.c2 >= MAX_COL;
}

export class Ops {
  constructor(readonly ctx: EditContext) {}

  get sheet(): Sheet {
    return this.ctx.view.sheet;
  }

  /** Run an undoable mutation of the cells in `ranges` on `sheet`. Returns false in view mode. */
  region(sheet: Sheet, ranges: Range[], opts: RegionOptions, fn: () => void): boolean {
    const ctx = this.ctx;
    if (!ctx.canEdit()) return false;
    const view = ctx.view;
    const selBefore = view.sheet === sheet ? view.selection : undefined;
    const extras = opts.extra ?? [];
    const before = ranges.map((r) => snapshot(sheet, r));
    const exBefore = extras.map((e) => e.save());
    ctx.calc.begin();
    try {
      fn();
    } finally {
      const after = ranges.map((r) => snapshot(sheet, r));
      const exAfter = extras.map((e) => e.save());
      this.notify(sheet, before, after, opts);
      const selAfter = opts.selectAfter;
      if (selAfter && view.sheet === sheet) view.setSelection(selAfter);
      const apply = (snaps: CellSnapshot[], other: CellSnapshot[], ex: unknown[], sel: Selection | undefined): void => {
        ctx.showSheet(sheet);
        ctx.calc.begin();
        for (const s of snaps) restore(sheet, s);
        extras.forEach((e, i) => e.load(ex[i]));
        this.notify(sheet, other, snaps, opts);
        if (sel) view.setSelection(sel);
        ctx.changed();
      };
      ctx.undo.push({
        label: opts.label,
        mergeKey: opts.mergeKey,
        undo: () => apply(before, after, exBefore, selBefore),
        redo: () => apply(after, before, exAfter, selAfter ?? selBefore),
      });
      ctx.changed();
    }
    return true;
  }

  /** Tell the formula engine and the view what changed. */
  private notify(sheet: Sheet, a: CellSnapshot[], b: CellSnapshot[], opts: RegionOptions): void {
    const calc = this.ctx.calc;
    if (opts.values !== false) {
      const tell = (r: number, c: number): void => calc.cellChanged(sheet, r, c);
      for (const s of a) forEachSnapCell(s, tell);
      for (const s of b) forEachSnapCell(s, tell);
    }
    calc.end();
    sheet.touch();
    const view = this.ctx.view;
    if (view.sheet !== sheet) return;
    if (opts.layout) view.invalidateLayout();
    else for (const s of b) view.invalidate(s.range);
  }

  // ----- typing ------------------------------------------------------------------------------

  /** Commit typed text into (row, col); with `targets`, into every cell of them (Ctrl+Enter). */
  setEntry(row: number, col: number, text: string, targets?: Range[]): boolean {
    const sheet = this.sheet;
    const wb = this.ctx.wb;
    const st = wb.styles.resolve(sheet.getStyle(row, col));
    const parsed = parseInput(text, { currentFmt: st.numFmt, date1904: wb.date1904 });
    const ranges = targets?.length ? targets.map((r) => clampRange(r, sheet)) : [{ r1: row, c1: col, r2: row, c2: col }];
    const multiline = parsed.kind === 'value' && typeof parsed.value === 'string' && parsed.value.includes('\n');
    const wraps = multiline || wb.styles.resolve(sheet.getStyle(row, col)).alignment.wrapText;
    const fitRow = wraps && !sheet.rows.get(row)?.customHeight && ranges.length === 1;
    const extra = fitRow ? [axisExtra(sheet.rows, row, row)] : [];
    return this.region(sheet, ranges, { label: 'Typing', extra, layout: fitRow }, () => {
      for (const r of ranges) {
        const area = (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);
        if (area > MAX_FILL_AREA) continue;
        for (let rr = r.r1; rr <= r.r2; rr++) {
          for (let cc = r.c1; cc <= r.c2; cc++) this.writeParsed(sheet, rr, cc, parsed, rr - row, cc - col, multiline);
        }
      }
      if (fitRow) this.autoRowHeight(sheet, row);
    });
  }

  private writeParsed(sheet: Sheet, r: number, c: number, p: ParsedInput, dr: number, dc: number, multiline: boolean): void {
    const styles = this.ctx.wb.styles;
    const xf0 = sheet.getStyle(r, c);
    let xf = xf0;
    if (p.kind === 'empty') {
      sheet.setValue(r, c, null);
    } else if (p.kind === 'formula') {
      const f = dr || dc ? translateFormula(p.formula, dr, dc) : p.formula;
      sheet.setFormula(r, c, f, null);
      const fmt = impliedFormulaFormat(sheet, f, styles.resolve(xf).numFmt);
      if (fmt) xf = styles.derive(xf, { numFmt: fmt });
    } else {
      sheet.setValue(r, c, p.value);
      if (p.numFmt) xf = styles.derive(xf, { numFmt: p.numFmt });
      xf = withQuotePrefix(styles, xf, !!p.quotePrefix);
      if (multiline && !styles.resolve(xf).alignment.wrapText) xf = styles.derive(xf, { alignment: { wrapText: true } });
    }
    if (xf !== sheet.cells.style(r, c)) sheet.setStyle(r, c, xf);
  }

  /** Grow a row (without a custom height) to fit wrapped text, like Excel does on entry. */
  autoRowHeight(sheet: Sheet, row: number): void {
    const view = this.ctx.view;
    if (view.sheet !== sheet) return;
    view.invalidateLayout();
    const px = autofitSize(view, 'row', row);
    const cur = view.rows.size(row);
    if (px > cur) sheet.rows.set(row, { ht: pxToPt(px) });
  }

  // ----- clearing ----------------------------------------------------------------------------

  /** Delete key: values and formulas go, formatting stays. */
  clearContents(ranges: Range[]): boolean {
    const sheet = this.sheet;
    return this.region(sheet, ranges.map((r) => clampRange(r, sheet)), { label: 'Clear contents' }, () => {
      for (const r of ranges) {
        const cells: number[] = [];
        sheet.cells.forEachInRange(r.r1, r.c1, Math.min(r.r2, MAX_ROW), Math.min(r.c2, MAX_COL), (rr, cc, b, i) => {
          if (b.t[i]! > 1 || (b.f && b.f[i])) cells.push(rr, cc);
        });
        for (let k = 0; k < cells.length; k += 2) sheet.setValue(cells[k]!, cells[k + 1]!, null);
      }
    });
  }

  clearFormats(ranges: Range[]): boolean {
    return this.formatCells(ranges, () => 0, 'Clear formats', { resetAxis: true });
  }

  clearAll(ranges: Range[]): boolean {
    const sheet = this.sheet;
    const rs = ranges.map((r) => clampRange(r, sheet));
    return this.region(sheet, rs, { label: 'Clear all', layout: true, extra: [mergesExtra(sheet)] }, () => {
      for (const r of rs) {
        const cells: number[] = [];
        sheet.cells.forEachInRange(r.r1, r.c1, r.r2, r.c2, (rr, cc) => cells.push(rr, cc));
        for (let k = 0; k < cells.length; k += 2) sheet.clearCell(cells[k]!, cells[k + 1]!);
        sheet.merges.removeIntersecting(r);
      }
    });
  }

  // ----- formatting --------------------------------------------------------------------------

  /** Apply a style patch to every selected cell (whole rows/cols also set the row/col style). */
  applyPatch(ranges: Range[], patch: StylePatch, label = 'Format cells', mergeKey?: string): boolean {
    // Row heights follow wrap / font size / font face / rotation changes (rows without a manual height).
    const a = patch.alignment;
    const fitRows = patch.font?.sz !== undefined || patch.font?.name !== undefined || a?.wrapText !== undefined || a?.textRotation !== undefined;
    return this.formatCells(ranges, deriver(this.ctx.wb.styles, patch), label, { mergeKey, fitRows });
  }

  /**
   * Map every cell format in the ranges through `fn`. Empty cells get a style record only inside
   * bounded rectangles; whole rows/columns store the style on the row/column instead (like Excel).
   */
  formatCells(ranges: Range[], fn: (xf: number, r: number, c: number) => number | undefined, label: string, opts: { mergeKey?: string; resetAxis?: boolean; fitRows?: boolean } = {}): boolean {
    const sheet = this.sheet;
    const rs = ranges.map((r) => clampRange(r, sheet));
    const extra: Extra[] = [];
    let layout = false;
    const fit: number[] = [];
    if (opts.fitRows && this.ctx.view.sheet === sheet) {
      for (const r of rs) {
        const hi = Math.min(r.r2, sheet.cells.maxRow, r.r1 + MAX_FIT_ROWS);
        if (hi < r.r1) continue;
        extra.push(axisExtra(sheet.rows, r.r1, hi));
        for (let i = r.r1; i <= hi && fit.length < MAX_FIT_ROWS; i++) fit.push(i);
        layout = true;
      }
    }
    for (const r of rs) {
      if (isWholeCol(r)) {
        extra.push(axisExtra(sheet.cols, r.c1, r.c2));
        layout = true;
      }
      if (isWholeRow(r)) {
        extra.push(axisExtra(sheet.rows, r.r1, r.r2));
        layout = true;
      }
    }
    return this.region(sheet, rs, { label, mergeKey: opts.mergeKey, values: false, extra, layout }, () => {
      for (const r of rs) {
        const wholeCol = isWholeCol(r);
        const wholeRow = isWholeRow(r);
        if (wholeCol && !wholeRow && r.c2 - r.c1 < 16384) {
          for (let c = r.c1; c <= r.c2; c++) {
            const cur = sheet.cols.get(c)?.style ?? 0;
            const next = fn(cur, -1, c);
            if (next !== undefined && next !== cur) sheet.cols.set(c, { style: next || undefined } as Partial<ColProps>);
          }
        }
        if (wholeRow && !wholeCol && r.r2 - r.r1 < 100000) {
          for (let rr = r.r1; rr <= r.r2; rr++) {
            const p = sheet.rows.get(rr);
            const cur = p?.customFormat ? p.s ?? 0 : 0;
            const next = fn(cur, rr, -1);
            if (next !== undefined && next !== cur) sheet.rows.set(rr, (next ? { s: next, customFormat: true } : { s: undefined, customFormat: undefined }) as Partial<RowProps>);
          }
        }
        const area = (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1);
        if (!wholeCol && !wholeRow && area <= MAX_FILL_AREA) {
          for (let rr = r.r1; rr <= r.r2; rr++) {
            for (let cc = r.c1; cc <= r.c2; cc++) {
              const cur = sheet.getStyle(rr, cc);
              const next = fn(cur, rr, cc);
              if (next !== undefined && (next !== cur || sheet.cells.type(rr, cc) === 0)) sheet.setStyle(rr, cc, next);
            }
          }
        } else {
          // Existing cells only.
          const cells: number[] = [];
          sheet.cells.forEachInRange(r.r1, r.c1, r.r2, r.c2, (rr, cc) => cells.push(rr, cc));
          for (let k = 0; k < cells.length; k += 2) {
            const rr = cells[k]!;
            const cc = cells[k + 1]!;
            const cur = sheet.cells.style(rr, cc);
            const next = fn(cur, rr, cc);
            if (next !== undefined && next !== cur) sheet.setStyle(rr, cc, next);
          }
        }
      }
      if (fit.length) fitRows(this.ctx.view, fit);
    });
  }

  setBorders(ranges: Range[], preset: BorderPreset, edge: BorderEdge): boolean {
    const styles = this.ctx.wb.styles;
    const memo = new Map<string, number>();
    return this.formatCells(ranges, (xf, r, c) => {
      const range = ranges.find((x) => r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2) ?? ranges[0]!;
      const p = borderPatch(preset, range, r < 0 ? range.r1 : r, c < 0 ? range.c1 : c, edge);
      if (p === undefined) return undefined;
      const key = xf + '|' + JSON.stringify(p);
      let out = memo.get(key);
      if (out === undefined) {
        out = styles.derive(xf, { border: p });
        memo.set(key, out);
      }
      return out;
    }, 'Borders');
  }

  // ----- merges ------------------------------------------------------------------------------

  /** Merge each range (keeping only the top-left value, as Excel does); `center` also centres it. */
  merge(ranges: Range[], center: boolean): boolean {
    const sheet = this.sheet;
    const rs = ranges.filter((r) => r.r1 !== r.r2 || r.c1 !== r.c2).map((r) => clampRange(r, sheet));
    if (!rs.length) return false;
    if (rs.some((r) => (r.r2 - r.r1 + 1) * (r.c2 - r.c1 + 1) > 1_000_000)) {
      this.ctx.message('This range is too large to merge.');
      return false;
    }
    const styles = this.ctx.wb.styles;
    return this.region(sheet, rs, { label: 'Merge cells', layout: true, extra: [mergesExtra(sheet)] }, () => {
      for (const r of rs) {
        sheet.merges.removeIntersecting(r);
        const cells: number[] = [];
        sheet.cells.forEachInRange(r.r1, r.c1, r.r2, r.c2, (rr, cc, b, i) => {
          if ((rr !== r.r1 || cc !== r.c1) && (b.t[i]! > 1 || (b.f && b.f[i]))) cells.push(rr, cc);
        });
        for (let k = 0; k < cells.length; k += 2) sheet.setValue(cells[k]!, cells[k + 1]!, null);
        sheet.merges.add(r);
        if (center) {
          const xf = sheet.getStyle(r.r1, r.c1);
          sheet.setStyle(r.r1, r.c1, styles.derive(xf, { alignment: { horizontal: 'center', vertical: 'center' } }));
        }
      }
    });
  }

  unmerge(ranges: Range[]): boolean {
    const sheet = this.sheet;
    const hit = ranges.flatMap((r) => sheet.merges.intersecting(r));
    if (!hit.length) return false;
    return this.region(sheet, hit, { label: 'Unmerge cells', layout: true, extra: [mergesExtra(sheet)] }, () => {
      for (const m of hit) sheet.merges.removeIntersecting(m);
    });
  }
}

/** A General formula cell takes the format of what it obviously computes (dates, currency). */
function impliedFormulaFormat(sheet: Sheet, f: string, current: string): string | null {
  if (current !== 'General' && current !== '') return null;
  const up = f.trim().toUpperCase();
  if (/^TODAY\(\s*\)$/.test(up)) return 'm/d/yyyy';
  if (/^NOW\(\s*\)$/.test(up)) return 'm/d/yyyy h:mm';
  if (/^(DATE|EDATE|EOMONTH|WORKDAY)\(/.test(up)) return 'm/d/yyyy';
  if (/[*/^]/.test(f)) return null;
  try {
    const first = tokenize(f).find((t) => t.type === 'ref' || t.type === 'func');
    if (!first || first.type !== 'ref' || !first.ref || first.ref.sheet !== null || first.ref.kind !== 'cell') return null;
    const st = sheet.ctx.styles.resolve(sheet.getStyle(first.ref.r1, first.ref.c1));
    const code = st.numFmt;
    if (code === 'General' || code === '@') return null;
    return code;
  } catch {
    return null;
  }
}
