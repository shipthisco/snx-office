/**
 * Copy / cut / paste and AutoFill on top of Ops. Internal pastes are lossless (raw values, formulas
 * translated by the offset, exact cell formats, merges); external pastes go through the same input
 * parsing as typing, plus basic styles read from clipboard HTML.
 */
import { MAX_COL, MAX_ROW, translateFormula, type Range, type Sheet, type StylePatch, type StyleSheet } from '../model';
import { formatCell } from '../view/cellCache';
import { lastRange, type Selection } from '../view/selection';
import { mergesExtra, type EditContext, type Ops } from './ops';
import { snapshot, type CellSnapshot } from './snapshot';
import { clipToken, parseHtmlTable, r1c1ToA1, parseTsv, toHtml, toTsv, type ClipGrid, type ClipStyle, type HtmlCellOut, type InternalClip } from './clipboard';
import { parseInput } from './input';
import { extendSeries } from './fill';
import { withDateSystem } from '../../formula/dates';
import { moveRefsInFormula } from '../../formula/rewrite';
import type { Scalar } from '../../formula/types';
import { withQuotePrefix } from './formats';

const MAX_HTML_CELLS = 50_000;
const MAX_PASTE_CELLS = 2_000_000;

let tokenSeq = 0;

export class Transfer {
  internal: InternalClip | null = null;

  constructor(private ctx: EditContext, private ops: Ops) {}

  /** Clipboard flavours for the current selection (null with a multi-range selection). */
  copy(cut: boolean): { text: string; html: string } | null {
    const view = this.ctx.view;
    const sel = view.selection;
    if (sel.ranges.length > 1) {
      this.ctx.message('This action does not work on multiple selections.');
      return null;
    }
    const sheet = view.sheet;
    const range = usedPart(sheet, lastRange(sel));
    const snap = snapshot(sheet, range);
    const wb = this.ctx.wb;
    const rows: string[][] = [];
    const cells = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
    const html: HtmlCellOut[][] = [];
    const withHtml = cells <= MAX_HTML_CELLS;
    const merges = sheet.merges.intersecting(range);
    for (let r = range.r1; r <= range.r2; r++) {
      const row: string[] = [];
      const hrow: HtmlCellOut[] = [];
      for (let c = range.c1; c <= range.c2; c++) {
        const text = sheet.cells.type(r, c) > 1 ? formatCell(sheet, r, c, wb.date1904).text : '';
        row.push(text);
        if (withHtml) {
          const out: HtmlCellOut = { text, style: cssFor(wb.styles, sheet.getStyle(r, c)) };
          const v = sheet.getValue(r, c);
          if (typeof v === 'number') out.num = v;
          const m = merges.find((x) => x.r1 <= r && r <= x.r2 && x.c1 <= c && c <= x.c2);
          if (m) {
            if (m.r1 === r && m.c1 === c) {
              out.colspan = Math.min(m.c2, range.c2) - c + 1;
              out.rowspan = Math.min(m.r2, range.r2) - r + 1;
            } else out.skip = true;
          }
          hrow.push(out);
        }
      }
      rows.push(row);
      if (withHtml) html.push(hrow);
    }
    const token = `snx-${Date.now().toString(36)}-${++tokenSeq}`;
    this.internal = { token, sheet, range, snap, merges: merges.map((m) => ({ ...m })), cut, version: sheet.version };
    view.extra = [{ range, color: '#1a73e8', dashed: true }];
    view.requestRender();
    const widths: number[] = [];
    if (withHtml) for (let c = range.c1; c <= range.c2; c++) widths.push(view.cols.size(c));
    return { text: toTsv(rows), html: withHtml ? toHtml(html, token, widths) : '' };
  }

  /** Forget the copied range (Escape, or after a cut was pasted). */
  clearMarquee(): void {
    if (this.ctx.view.extra.length) {
      this.ctx.view.extra = [];
      this.ctx.view.requestRender();
    }
    if (this.internal?.cut) this.internal = null;
  }

  /** Paste clipboard data at the selection. */
  paste(data: { text?: string; html?: string }, valuesOnly = false): boolean {
    if (!this.ctx.canEdit()) return false;
    const token = data.html ? clipToken(data.html) : null;
    const clip = this.internal;
    if (clip && ((token && token === clip.token) || (!data.html && !data.text))) return this.pasteInternal(clip, valuesOnly);
    if (data.html) {
      const grid = parseHtmlTable(data.html);
      if (grid && grid.rows.length) return this.pasteGrid(grid, valuesOnly);
    }
    if (data.text !== undefined && data.text !== '') {
      const rows = parseTsv(data.text);
      return this.pasteGrid({ rows: rows.map((r) => r.map((text) => ({ text }))), merges: [] }, true);
    }
    return false;
  }

  /** Destination ranges: the source size at the active cell, or tiled over a selection that is a multiple of it. */
  private targets(h: number, w: number): { dest: Range; tilesR: number; tilesC: number } {
    const sel = this.ctx.view.selection;
    const t = lastRange(sel);
    const th = t.r2 - t.r1 + 1;
    const tw = t.c2 - t.c1 + 1;
    let tilesR = 1;
    let tilesC = 1;
    if (sel.ranges.length === 1 && th % h === 0 && tw % w === 0 && th * tw <= MAX_PASTE_CELLS) {
      tilesR = th / h;
      tilesC = tw / w;
    }
    const r1 = sel.ranges.length === 1 ? t.r1 : sel.active.row;
    const c1 = sel.ranges.length === 1 ? t.c1 : sel.active.col;
    return { dest: { r1, c1, r2: Math.min(MAX_ROW, r1 + h * tilesR - 1), c2: Math.min(MAX_COL, c1 + w * tilesC - 1) }, tilesR, tilesC };
  }

  private pasteInternal(clip: InternalClip, valuesOnly: boolean): boolean {
    const sheet = this.ctx.view.sheet;
    const src = clip.range;
    const h = src.r2 - src.r1 + 1;
    const w = src.c2 - src.c1 + 1;
    if (clip.cut && clip.sheet.version !== clip.version) {
      this.internal = null;
      this.clearMarquee();
      return false;
    }
    const { dest, tilesR, tilesC } = clip.cut ? { dest: this.targets(h, w).dest, tilesR: 1, tilesC: 1 } : this.targets(h, w);
    const sameBook = clip.sheet.ctx === sheet.ctx;
    const map = sameBook ? null : styleMapper(clip.sheet.ctx.styles, sheet.ctx.styles);
    const snap = clip.snap;
    const cut = clip.cut && !valuesOnly;
    const ranges = [dest];
    if (cut && clip.sheet === sheet) ranges.push(src);
    const dr0 = dest.r1 - src.r1;
    const dc0 = dest.c1 - src.c1;
    const move = cut && sameBook
      ? (t: string): string => moveRefsInFormula(t, clip.sheet.name, sheet.name, clip.sheet.name, src, sheet.name, dr0, dc0)
      : undefined;
    // formulas elsewhere that point into the cut block follow it (computed before the block moves)
    const fixes = move ? this.dependentFixes(clip.sheet, src, sheet, dest, dr0, dc0) : [];
    const run = (): void => {
      if (cut && clip.sheet !== sheet) {
        this.ops.region(clip.sheet, [src], { label: 'Cut' }, () => clearRange(clip.sheet, src, false));
      }
      this.ops.region(sheet, ranges, {
        label: 'Paste', layout: !valuesOnly, extra: valuesOnly ? [] : [mergesExtra(sheet)],
        selectAfter: { ranges: [dest], active: { row: dest.r1, col: dest.c1 }, anchor: { row: dest.r1, col: dest.c1 } },
      }, () => {
        if (cut && clip.sheet === sheet) clearRange(sheet, src, false);
        clearRange(sheet, dest, valuesOnly);
        if (!valuesOnly) sheet.merges.removeIntersecting(dest);
        for (let tr = 0; tr < tilesR; tr++) {
          for (let tc = 0; tc < tilesC; tc++) {
            const dr = dest.r1 + tr * h - src.r1;
            const dc = dest.c1 + tc * w - src.c1;
            writeSnapshot(clip.sheet, snap, sheet, dr, dc, { valuesOnly, cut, sameBook, map, move });
            if (!valuesOnly) for (const m of clip.merges) sheet.merges.add({ r1: m.r1 + dr, c1: m.c1 + dc, r2: m.r2 + dr, c2: m.c2 + dc });
          }
        }
      });
      for (const fx of fixes) {
        const cells = fx.cells.map((x) => ({ r1: x.row, c1: x.col, r2: x.row, c2: x.col }));
        this.ops.region(fx.sheet, cells, { label: 'Paste', values: true }, () => {
          for (const x of fx.cells) fx.sheet.setFormula(x.row, x.col, x.text, fx.sheet.getValue(x.row, x.col));
        });
      }
    };
    this.ctx.undo.transact(run);
    if (cut) {
      this.internal = null;
      this.clearMarquee();
    }
    return true;
  }

  /** Rewritten formulas of the cells (outside the block and the destination) that reference the cut block. */
  private dependentFixes(from: Sheet, src: Range, to: Sheet, dest: Range, dr: number, dc: number): { sheet: Sheet; cells: { row: number; col: number; text: string }[] }[] {
    const wb = this.ctx.wb;
    const r2 = Math.min(src.r2, from.cells.maxRow);
    const c2 = Math.min(src.c2, from.cells.maxCol);
    if ((r2 - src.r1 + 1) * (c2 - src.c1 + 1) > MAX_PASTE_CELLS) return [];
    const engine = this.ctx.calc.ensure();
    const inside = (s: string, r: number, c: number, sh: Sheet, g: Range): boolean =>
      s.toLowerCase() === sh.name.toLowerCase() && r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2;
    const seen = new Set<string>();
    const bySheet = new Map<Sheet, { row: number; col: number; text: string }[]>();
    for (let r = src.r1; r <= r2; r++)
      for (let c = src.c1; c <= c2; c++)
        for (const a of engine.dependentsOf({ sheet: from.name, row: r, col: c })) {
          const key = a.sheet + '!' + a.row + ',' + a.col;
          if (seen.has(key)) continue;
          seen.add(key);
          if (inside(a.sheet, a.row, a.col, from, src) || inside(a.sheet, a.row, a.col, to, dest)) continue;
          const sh = wb.getSheet(a.sheet);
          const f = sh?.getFormula(a.row, a.col);
          if (!sh || !f) continue;
          const text = moveRefsInFormula(f, sh.name, sh.name, from.name, src, to.name, dr, dc);
          if (text === f) continue;
          let list = bySheet.get(sh);
          if (!list) bySheet.set(sh, (list = []));
          list.push({ row: a.row, col: a.col, text });
        }
    return [...bySheet].map(([sheet, cells]) => ({ sheet, cells }));
  }

  private pasteGrid(grid: ClipGrid, valuesOnly: boolean): boolean {
    const sheet = this.ctx.view.sheet;
    const h = grid.rows.length;
    const w = Math.max(1, ...grid.rows.map((r) => r.length));
    if (h * w > MAX_PASTE_CELLS) {
      this.ctx.message('The clipboard content is too large to paste.');
      return false;
    }
    const { dest, tilesR, tilesC } = this.targets(h, w);
    const styles = this.ctx.wb.styles;
    const date1904 = this.ctx.wb.date1904;
    const patchMemo = new Map<string, StylePatch | null>();
    return this.ops.region(sheet, [dest], {
      label: 'Paste', layout: !valuesOnly, extra: valuesOnly ? [] : [mergesExtra(sheet)],
      selectAfter: { ranges: [dest], active: { row: dest.r1, col: dest.c1 }, anchor: { row: dest.r1, col: dest.c1 } },
    }, () => {
      clearRange(sheet, dest, true);
      if (!valuesOnly) sheet.merges.removeIntersecting(dest);
      for (let tr = 0; tr < tilesR; tr++) {
        for (let tc = 0; tc < tilesC; tc++) {
          for (let i = 0; i < h; i++) {
            const row = grid.rows[i]!;
            for (let j = 0; j < row.length; j++) {
              const cell = row[j]!;
              const r = dest.r1 + tr * h + i;
              const c = dest.c1 + tc * w + j;
              if (r > MAX_ROW || c > MAX_COL) continue;
              let xf = sheet.getStyle(r, c);
              if (!valuesOnly && cell.style) {
                const key = JSON.stringify(cell.style);
                let patch = patchMemo.get(key);
                if (patch === undefined) patchMemo.set(key, (patch = clipPatch(cell.style)));
                if (patch) xf = styles.derive(xf, patch);
              }
              if (cell.formulaR1C1 !== undefined && !valuesOnly) sheet.setFormula(r, c, r1c1ToA1(cell.formulaR1C1, r, c), cell.num ?? null);
              else if (cell.num !== undefined) sheet.setValue(r, c, cell.num);
              else if (cell.text !== '') {
                const p = parseInput(cell.text, { currentFmt: styles.resolve(xf).numFmt, date1904 });
                if (p.kind === 'formula') sheet.setFormula(r, c, p.formula, null);
                else if (p.kind === 'value') {
                  sheet.setValue(r, c, p.value);
                  if (p.numFmt && !cell.style?.numFmt) xf = styles.derive(xf, { numFmt: p.numFmt });
                  if (p.quotePrefix) xf = withQuotePrefix(styles, xf, true);
                }
              }
              if (xf !== sheet.getStyle(r, c) || (xf && sheet.cells.type(r, c) === 0)) sheet.setStyle(r, c, xf);
            }
          }
          if (!valuesOnly) for (const m of grid.merges) sheet.merges.add({ r1: m.r1 + dest.r1 + tr * h, c1: m.c1 + dest.c1 + tc * w, r2: m.r2 + dest.r1 + tr * h, c2: m.c2 + dest.c1 + tc * w });
        }
      }
    });
  }

  // ----- fill ---------------------------------------------------------------------------------

  /**
   * AutoFill from `src` to `dest` (dest contains src and extends it along one axis). `copy` forces
   * repetition instead of a series. A dest inside src clears the cells left out.
   */
  fill(src: Range, dest: Range, copy = false): boolean {
    const sheet = this.ctx.view.sheet;
    if (dest.r1 >= src.r1 && dest.r2 <= src.r2 && dest.c1 >= src.c1 && dest.c2 <= src.c2) {
      // Shrinking: clear what was dragged back over.
      const cleared: Range[] = [];
      if (dest.r2 < src.r2) cleared.push({ r1: dest.r2 + 1, c1: src.c1, r2: src.r2, c2: src.c2 });
      if (dest.c2 < src.c2) cleared.push({ r1: src.r1, c1: dest.c2 + 1, r2: src.r2, c2: src.c2 });
      return cleared.length ? this.ops.clearContents(cleared) : false;
    }
    const vertical = dest.r1 < src.r1 || dest.r2 > src.r2;
    const backward = vertical ? dest.r1 < src.r1 : dest.c1 < src.c1;
    const len = vertical ? src.r2 - src.r1 + 1 : src.c2 - src.c1 + 1;
    const count = vertical ? dest.r2 - dest.r1 + 1 - len : dest.c2 - dest.c1 + 1 - len;
    const target: Range = vertical
      ? backward ? { r1: dest.r1, c1: src.c1, r2: src.r1 - 1, c2: src.c2 } : { r1: src.r2 + 1, c1: src.c1, r2: dest.r2, c2: src.c2 }
      : backward ? { r1: src.r1, c1: dest.c1, r2: src.r2, c2: src.c1 - 1 } : { r1: src.r1, c1: src.c2 + 1, r2: src.r2, c2: dest.c2 };
    if ((target.r2 - target.r1 + 1) * (target.c2 - target.c1 + 1) > MAX_PASTE_CELLS) return false;
    const styles = this.ctx.wb.styles;
    const sel: Selection = { ranges: [dest], active: this.ctx.view.selection.active, anchor: { row: dest.r1, col: dest.c1 } };
    return this.ops.region(sheet, [target], { label: 'Fill', selectAfter: sel }, () => {
      clearRange(sheet, target, false);
      const lanes = vertical ? src.c2 - src.c1 + 1 : src.r2 - src.r1 + 1;
      for (let l = 0; l < lanes; l++) {
        const at = (i: number): [number, number] => (vertical ? [src.r1 + i, src.c1 + l] : [src.r1 + l, src.c1 + i]);
        const vals: Scalar[] = [];
        let formulas = false;
        for (let i = 0; i < len; i++) {
          const [r, c] = at(i);
          vals.push(sheet.getValue(r, c));
          if (sheet.getFormula(r, c) !== null) formulas = true;
        }
        const [r0, c0] = at(0);
        const series = copy || formulas ? null : withDateSystem(this.ctx.wb.date1904, () => extendSeries(vals, styles.isDate(sheet.getStyle(r0, c0)), count, backward));
        for (let k = 0; k < count; k++) {
          // Source index this target repeats (pattern cycling), and the target position.
          const si = backward ? len - 1 - (k % len) : k % len;
          const ti = backward ? -(k + 1) : len + k;
          const [sr, sc] = at(si);
          const [tr, tc] = at(ti);
          const xf = sheet.getStyle(sr, sc);
          if (series) sheet.setValue(tr, tc, series[k]!);
          else {
            const f = sheet.getFormula(sr, sc);
            if (f !== null) sheet.setFormula(tr, tc, translateFormula(f, tr - sr, tc - sc), null);
            else {
              const v = sheet.getValue(sr, sc);
              const rich = sheet.getRich(sr, sc);
              if (rich) sheet.setRichText(tr, tc, rich);
              else if (v !== null) sheet.setValue(tr, tc, v);
            }
          }
          if (xf || sheet.cells.type(tr, tc) !== 0) sheet.setStyle(tr, tc, xf);
        }
      }
    });
  }
}

/** The selected range clipped to the sheet's used extent (whole-column copies stay cheap). */
function usedPart(sheet: Sheet, r: Range): Range {
  const maxR = Math.max(0, sheet.cells.maxRow);
  const maxC = Math.max(0, sheet.cells.maxCol);
  return { r1: r.r1, c1: r.c1, r2: Math.max(r.r1, Math.min(r.r2, maxR)), c2: Math.max(r.c1, Math.min(r.c2, maxC)) };
}

/** Remove cells in a range (valuesOnly keeps formats). */
function clearRange(sheet: Sheet, r: Range, keepFormats: boolean): void {
  const cells: number[] = [];
  sheet.cells.forEachInRange(r.r1, r.c1, r.r2, r.c2, (rr, cc) => cells.push(rr, cc));
  for (let k = 0; k < cells.length; k += 2) {
    if (keepFormats) sheet.setValue(cells[k]!, cells[k + 1]!, null);
    else sheet.clearCell(cells[k]!, cells[k + 1]!);
  }
}

interface WriteOpts {
  valuesOnly: boolean;
  cut: boolean;
  sameBook: boolean;
  map: ((xf: number) => number) | null;
  /** Cut & paste: rewrite a moved formula (references inside the block follow it). */
  move?: (text: string) => string;
}

function writeSnapshot(from: Sheet, snap: CellSnapshot, to: Sheet, dr: number, dc: number, o: WriteOpts): void {
  const store = to.cells;
  for (let k = 0; k < snap.rows.length; k++) {
    const r = snap.rows[k]! + dr;
    const c = snap.cols[k]! + dc;
    if (r < 0 || c < 0 || r > MAX_ROW || c > MAX_COL) continue;
    const t = snap.types[k]!;
    const f = snap.formulas[k];
    const fText = f ? ('follower' in f ? f.text : f.text) : null;
    if (!o.valuesOnly) {
      const s = snap.styles[k]!;
      const xf = o.map ? o.map(s) : s;
      if (xf) to.setStyle(r, c, xf);
    }
    if (fText !== null && !o.valuesOnly) {
      to.setFormula(r, c, o.cut ? (o.move ? o.move(fText) : fText) : translateFormula(fText, dr, dc), o.sameBook ? null : from.decode(t, snap.pays[k]!));
      if (o.sameBook && t > 1) store.setValue(r, c, t, snap.pays[k]!);
    } else if (t > 1) {
      if (o.sameBook) {
        store.setFormulaId(r, c, 0);
        store.setValue(r, c, t, snap.pays[k]!);
      } else to.setValue(r, c, from.decode(t, snap.pays[k]!));
    }
  }
  to.touch();
}

/** Map cell formats between two workbooks' style tables. */
function styleMapper(from: StyleSheet, to: StyleSheet): (xf: number) => number {
  const memo = new Map<number, number>();
  return (xf) => {
    let out = memo.get(xf);
    if (out === undefined) {
      if (xf === 0) out = 0;
      else {
        const st = from.resolve(xf);
        out = to.derive(0, {
          font: { ...st.font },
          fill: st.fill.patternType && st.fill.patternType !== 'none' ? { ...st.fill } : null,
          border: Object.keys(st.border).length ? { ...st.border } : null,
          numFmt: st.numFmt,
          alignment: Object.keys(st.alignment).length ? { ...st.alignment } : null,
        });
      }
      memo.set(xf, out);
    }
    return out;
  };
}

function clipPatch(s: ClipStyle): StylePatch | null {
  const p: StylePatch = {};
  const font: StylePatch['font'] = {};
  if (s.b) font.b = true;
  if (s.i) font.i = true;
  if (s.u) font.u = 'single';
  if (s.strike) font.strike = true;
  if (s.color) font.color = { rgb: 'FF' + s.color };
  if (s.fontSize && s.fontSize !== 11) font.sz = s.fontSize;
  if (Object.keys(font).length) p.font = font;
  if (s.bg) p.fill = { patternType: 'solid', fg: { rgb: 'FF' + s.bg } };
  const al: NonNullable<StylePatch['alignment']> = {};
  if (s.align) al.horizontal = s.align;
  if (s.valign) al.vertical = s.valign;
  if (s.wrap) al.wrapText = true;
  if (Object.keys(al).length) p.alignment = al;
  if (s.numFmt && s.numFmt !== 'General') p.numFmt = s.numFmt;
  return Object.keys(p).length ? p : null;
}

/** Inline CSS for a cell format (HTML clipboard). */
function cssFor(styles: StyleSheet, xf: number): string {
  if (!xf) return '';
  const st = styles.resolve(xf);
  const css: string[] = [];
  const f = st.font;
  if (f.b) css.push('font-weight:bold');
  if (f.i) css.push('font-style:italic');
  const deco = [f.u && f.u !== 'none' ? 'underline' : '', f.strike ? 'line-through' : ''].filter(Boolean).join(' ');
  if (deco) css.push('text-decoration:' + deco);
  const color = styles.colors.css(f.color, null);
  if (color && color.toLowerCase() !== '#000000') css.push('color:' + color);
  if (f.sz && f.sz !== 11) css.push(`font-size:${f.sz}pt`);
  if (f.name) css.push(`font-family:${f.name}`);
  const fill = st.fill.patternType === 'solid' ? styles.colors.css(st.fill.fg, null) : null;
  if (fill) css.push('background-color:' + fill);
  const h = st.alignment.horizontal;
  if (h === 'center' || h === 'right' || h === 'left') css.push('text-align:' + h);
  if (st.numFmt !== 'General') css.push(`mso-number-format:"${st.numFmt.replace(/"/g, '\\0022')}"`);
  for (const side of ['top', 'right', 'bottom', 'left'] as const) {
    const e = st.border[side];
    if (e?.style) css.push(`border-${side}:${e.style === 'thick' ? 2 : 1}px ${e.style === 'double' ? 'double' : e.style.includes('ash') ? 'dashed' : e.style === 'dotted' ? 'dotted' : 'solid'} ${styles.colors.css(e.color, '#000000')}`);
  }
  return css.join(';');
}
