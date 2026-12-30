/**
 * User-level actions (keys, toolbar buttons, menu items) built on the commands. Each checks the mode, runs a
 * model command against the current selection and records it through DocxEditor.apply.
 */
import type { Pos, ResolvedPara, ResolvedRun, RunProps, TableCell } from '../model';
import {
  applyRunProps, cellOfParagraph, clearRunFormatting, getParagraph, insertImage, insertRow, insertTable,
  paragraphLength, propsAt, setParagraphProps, type Patch,
} from '../model';
import * as C from './commands';
import type { DocxEditor } from './editor';
import { edgeParagraph } from './nav';

const typing = new WeakMap<DocxEditor, { word: number; lastSpace: boolean; delWord: number }>();

function seq(ed: DocxEditor): { word: number; lastSpace: boolean; delWord: number } {
  let s = typing.get(ed);
  if (!s) typing.set(ed, (s = { word: 0, lastSpace: false, delWord: 0 }));
  return s;
}

function ready(ed: DocxEditor): ed is DocxEditor & { sel: C.Sel } {
  return ed.isEditable() && !!ed.sel;
}

/** Type text at the caret (replacing the selection). Undo merges typing word by word. */
export function typeText(ed: DocxEditor, text: string): void {
  if (!ready(ed) || !text) return;
  const s = seq(ed);
  const space = /\s$/.test(text);
  if (!space && s.lastSpace) s.word++;
  s.lastSpace = space;
  const collapsed = C.isCollapsed(ed.sel);
  const r = C.typeText(ed.doc!, ed.sel, text, ed.pending);
  if (!collapsed) s.word++;
  ed.apply(r, { merge: collapsed ? 'type:' + s.word : undefined, label: 'Typing' });
}

export function backspace(ed: DocxEditor, word: boolean): void {
  if (!ready(ed)) return;
  const s = seq(ed);
  s.lastSpace = false;
  const r = C.deleteBackward(ed.doc!, ed.engine!.resolver, ed.sel, word);
  ed.apply(r, { merge: 'del:' + s.delWord });
}

export function del(ed: DocxEditor, word: boolean): void {
  if (!ready(ed)) return;
  ed.apply(C.deleteForward(ed.doc!, ed.sel, word), { merge: 'fdel:' + seq(ed).delWord });
}

/** Breaks undo merging (caret moved with the mouse or keys). */
export function breakMerge(ed: DocxEditor): void {
  const s = seq(ed);
  s.word++;
  s.delWord++;
}

export function enter(ed: DocxEditor): void {
  if (!ready(ed)) return;
  breakMerge(ed);
  ed.apply(C.enter(ed.doc!, ed.engine!.resolver, ed.sel), { label: 'Enter' });
}

export function insertBreak(ed: DocxEditor, kind: 'tab' | 'line' | 'page'): void {
  if (!ready(ed)) return;
  breakMerge(ed);
  ed.apply(C.insertBreakAt(ed.doc!, ed.sel, kind));
}

/** Tab: next cell in tables, list level at the start of list items, else a tab character. */
export function tab(ed: DocxEditor, back: boolean): void {
  if (!ed.sel || !ed.doc) return;
  const doc = ed.doc;
  const loc = cellOfParagraph(doc, ed.sel.focus.para);
  if (loc) return moveCell(ed, back ? -1 : 1);
  if (!ready(ed)) return;
  const res = ed.engine!.resolver;
  const paras = ed.selectedParagraphs();
  const atStart = C.isCollapsed(ed.sel) && ed.sel.focus.offset === 0;
  if (paras.length > 1 || atStart || back) {
    const r = C.changeListLevel(doc, res, paras, back ? -1 : 1);
    if (r) return void ed.apply(r, { select: ed.sel });
    if (back) return;
  }
  insertBreak(ed, 'tab');
}

/** Select the content of a cell. */
function selectCell(ed: DocxEditor, cell: TableCell): void {
  const a = edgeParagraph(cell.blocks, 1);
  const b = edgeParagraph(cell.blocks, -1);
  if (a && b) ed.setSelection({ para: a.id, offset: 0 }, { para: b.id, offset: paragraphLength(b) }, { scroll: true });
}

/** Move to the next / previous cell; Tab in the last cell adds a row. */
export function moveCell(ed: DocxEditor, dir: 1 | -1): void {
  const doc = ed.doc;
  if (!doc || !ed.sel) return;
  const loc = cellOfParagraph(doc, ed.sel.focus.para);
  if (!loc) return;
  const { table, rowIndex, cellIndex } = loc;
  let r = rowIndex;
  let c = cellIndex + dir;
  while (r >= 0 && r < table.rows.length) {
    const cells = table.rows[r].cells;
    if (c >= 0 && c < cells.length) {
      if (cells[c].props.vMerge !== 'continue') return selectCell(ed, cells[c]);
      c += dir;
      continue;
    }
    r += dir;
    if (r >= 0 && r < table.rows.length) c = dir === 1 ? 0 : table.rows[r].cells.length - 1;
  }
  if (dir === 1 && ready(ed)) ed.apply(insertRow(doc, table.id, table.rows.length - 1, 'below'));
}

// ------------------------------------------------------------------ formatting

/** Resolved paragraph and run at the selection start (pending caret formatting applied). */
export function effective(ed: DocxEditor): { para: ResolvedPara; run: ResolvedRun; props: RunProps; pos: Pos } | null {
  const doc = ed.doc;
  const r = ed.range();
  if (!doc || !r || !ed.engine) return null;
  const pos = r[0];
  const p = getParagraph(doc, pos.para);
  const collapsed = C.samePos(r[0], r[1]);
  let props: RunProps;
  if (collapsed) props = C.typingProps(doc, pos, ed.pending);
  else props = pos.offset < paragraphLength(p) ? propsAt(p.inlines, pos.offset + 1) : C.typingProps(doc, pos);
  const res = ed.engine.resolver;
  const para = res.paragraph(p.props);
  return { para, run: res.run(props, para.styleId), props, pos };
}

/** Apply a run-props patch to the selection, or to the pending caret formatting. */
export function formatRun(ed: DocxEditor, patch: Patch<RunProps>, merge?: string): void {
  if (!ready(ed)) return;
  if (C.isCollapsed(ed.sel)) {
    ed.pending = { ...(ed.pending ?? {}), ...patch };
    ed.scheduleUi();
    ed.focus();
    return;
  }
  const [a, b] = ed.range()!;
  ed.apply(applyRunProps(ed.doc!, a, b, patch), { select: ed.sel, merge });
}

export type ToggleKey = 'b' | 'i' | 'u' | 'strike' | 'superscript' | 'subscript';

export function isOn(run: ResolvedRun, k: ToggleKey): boolean {
  switch (k) {
    case 'b':
      return run.bold;
    case 'i':
      return run.italic;
    case 'u':
      return !!run.underline && run.underline !== 'none';
    case 'strike':
      return run.strike;
    case 'superscript':
    case 'subscript':
      return run.vertAlign === k;
  }
}

export function toggle(ed: DocxEditor, k: ToggleKey): void {
  const e = effective(ed);
  if (!e) return;
  const on = isOn(e.run, k);
  let patch: Patch<RunProps>;
  if (k === 'u') patch = { u: { val: on ? 'none' : 'single' } };
  else if (k === 'superscript' || k === 'subscript') patch = { vertAlign: on ? 'baseline' : k };
  else patch = { [k]: !on } as Patch<RunProps>;
  formatRun(ed, patch);
}

export const SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];

export function setFontSize(ed: DocxEditor, pt: number): void {
  if (!(pt > 0 && pt <= 1638)) return;
  const hp = Math.round(pt * 2);
  formatRun(ed, { sz: hp, szCs: hp });
}

export function growFont(ed: DocxEditor, dir: 1 | -1): void {
  const e = effective(ed);
  if (!e) return;
  const cur = e.run.sz / 2;
  const next = dir === 1 ? (SIZES.find((s) => s > cur) ?? cur + 10) : ([...SIZES].reverse().find((s) => s < cur) ?? Math.max(1, cur - 1));
  setFontSize(ed, next);
}

export function setFont(ed: DocxEditor, family: string): void {
  if (!family) return;
  formatRun(ed, { rFonts: { ascii: family, hAnsi: family, cs: family, eastAsia: family } });
}

export function setColor(ed: DocxEditor, hex: string): void {
  const v = hex.replace('#', '').toUpperCase();
  // The colour input fires while the picker is dragged: merge those into one undo step.
  formatRun(ed, { color: v ? { val: v } : null }, 'color');
}

export function setHighlight(ed: DocxEditor, name: string): void {
  formatRun(ed, { highlight: name && name !== 'none' ? name : null });
}

export function clearFormatting(ed: DocxEditor): void {
  if (!ready(ed)) return;
  ed.pending = null;
  const doc = ed.doc!;
  const [a, b] = ed.range()!;
  const ids = ed.selectedParagraphs().map((p) => p.id);
  const r = C.combine(
    C.isCollapsed(ed.sel) ? null : clearRunFormatting(doc, a, b),
    setParagraphProps(doc, ids, { styleId: null, jc: null, ind: null, spacing: null })
  );
  ed.apply(r, { select: ed.sel });
}

// ------------------------------------------------------------------ paragraphs

function paraCmd(ed: DocxEditor, run: (s: C.Sel) => ReturnType<typeof C.setAlign> | null): void {
  if (!ready(ed)) return;
  ed.apply(run(ed.sel), { select: ed.sel, keepPending: true });
}

/** Physical alignment from the toolbar; right-to-left paragraphs store left/right swapped (Word's convention). */
export const align = (ed: DocxEditor, jc: string): void =>
  paraCmd(ed, () => {
    const res = ed.engine!.resolver;
    const swap: Record<string, string> = { left: 'right', right: 'left' };
    return C.combine(...ed.selectedParagraphs().map((p) => setParagraphProps(ed.doc!, [p.id], { jc: res.paragraph(p.props).bidi ? (swap[jc] ?? jc) : jc })));
  });
export const lineSpacing = (ed: DocxEditor, m: number): void => paraCmd(ed, (s) => C.setLineSpacing(ed.doc!, s, m));
export const paraSpacing = (ed: DocxEditor, which: 'before' | 'after', pt: number): void => paraCmd(ed, (s) => C.setParaSpacing(ed.doc!, s, which, pt));
export const indent = (ed: DocxEditor, dir: 1 | -1): void => paraCmd(ed, (s) => C.indent(ed.doc!, ed.engine!.resolver, s, dir));
export const toggleList = (ed: DocxEditor, kind: 'bullet' | 'decimal'): void => paraCmd(ed, (s) => C.toggleList(ed.doc!, ed.engine!.resolver, s, kind));
export const listLevel = (ed: DocxEditor, dir: 1 | -1): void =>
  paraCmd(ed, () => C.changeListLevel(ed.doc!, ed.engine!.resolver, ed.selectedParagraphs(), dir));

export function setStyle(ed: DocxEditor, styleId: string): void {
  paraCmd(ed, () => setParagraphProps(ed.doc!, ed.selectedParagraphs().map((p) => p.id), { styleId }));
}

// ------------------------------------------------------------------ inserts

export function insertTableAt(ed: DocxEditor, rows: number, cols: number): void {
  if (!ready(ed)) return;
  breakMerge(ed);
  const pos = ed.range()![1];
  ed.apply(insertTable(ed.doc!, pos, rows, cols), { label: 'Insert table' });
}

export function insertLink(ed: DocxEditor, url: string, text: string): void {
  if (!ready(ed) || !url) return;
  ed.apply(C.linkCmd(ed.doc!, ed.sel, url, text));
}

/** Natural size of an image file in px (fallback 320×240 when it cannot be decoded here). */
async function imageSize(blob: Blob): Promise<{ w: number; h: number }> {
  try {
    if (typeof createImageBitmap === 'function') {
      const bmp = await createImageBitmap(blob);
      const s = { w: bmp.width, h: bmp.height };
      bmp.close();
      return s;
    }
  } catch {
    /* not decodable here */
  }
  return { w: 320, h: 240 };
}

export async function insertImageFile(ed: DocxEditor, file: Blob, name?: string): Promise<void> {
  if (!ready(ed)) return;
  if (ed.doc!.trackAs) return ed.refuse();
  const bytes = new Uint8Array(await file.arrayBuffer());
  const { w, h } = await imageSize(file);
  if (!ready(ed)) return;
  const page = ed.engine!.pages[ed.selPage];
  const maxW = page ? page.right - page.left : 624;
  const scale = Math.min(1, maxW / Math.max(1, w));
  const pos = ed.range()![1];
  const r = C.combine(C.isCollapsed(ed.sel) ? null : C.typeText(ed.doc!, ed.sel, ''), null);
  const at = r.caret ?? pos;
  const img = insertImage(ed.doc!, at, { bytes, mime: file.type || 'image/png', cx: w * scale * 9525, cy: h * scale * 9525, name });
  ed.apply(C.combine(r, img), { label: 'Insert image' });
}

// ------------------------------------------------------------------ format painter

export function togglePainter(ed: DocxEditor): void {
  if (ed.painter) ed.painter = null;
  else {
    const e = effective(ed);
    ed.painter = e ? e.props : null;
  }
  ed.app.classList.toggle('snx-docx-painting', !!ed.painter);
  ed.scheduleUi();
}

/** Apply the captured formatting to the selection (or the word at the caret) and leave painter mode. */
export function applyPainter(ed: DocxEditor): void {
  const props = ed.painter;
  ed.painter = null;
  ed.app.classList.remove('snx-docx-painting');
  if (!props || !ready(ed)) return;
  let [a, b] = ed.range()!;
  if (C.samePos(a, b)) [a, b] = ed.wordRange(a);
  if (C.samePos(a, b)) return;
  const doc = ed.doc!;
  const patch: Patch<RunProps> = { ...props };
  ed.apply(C.combine(clearRunFormatting(doc, a, b), applyRunProps(doc, a, b, patch)), { select: { anchor: a, focus: b } });
}

