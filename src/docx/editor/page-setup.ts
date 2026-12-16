/**
 * Page setup: paper size, orientation, margins and "different first page" for the caret's section or the whole
 * document, as one undoable edit. Also the section helpers shared by header/footer tools.
 */
import { h } from '../../core/dom';
import type { EditResult, Section } from '../model';
import { pageGeometry, sections, setSectionProps, topLevel } from '../model';
import type { DocxEditor } from './editor';
import { partOf } from '../layout';

export const PAPER: { id: string; label: string; w: number; h: number }[] = [
  { id: 'letter', label: 'Letter (8.5 × 11 in)', w: 12240, h: 15840 },
  { id: 'legal', label: 'Legal (8.5 × 14 in)', w: 12240, h: 20160 },
  { id: 'a4', label: 'A4 (21 × 29.7 cm)', w: 11906, h: 16838 },
  { id: 'a3', label: 'A3 (29.7 × 42 cm)', w: 16838, h: 23811 },
  { id: 'a5', label: 'A5 (14.8 × 21 cm)', w: 8391, h: 11906 },
  { id: 'executive', label: 'Executive (7.25 × 10.5 in)', w: 10440, h: 15120 },
  { id: 'tabloid', label: 'Tabloid (11 × 17 in)', w: 15840, h: 24480 },
];

/** Combine several applied edits into one undoable result (inverses run in reverse order). */
export function combine(rs: EditResult[]): EditResult {
  const out: EditResult = { inverse: [], changes: [] };
  for (let k = rs.length - 1; k >= 0; k--) out.inverse.push(...rs[k].inverse);
  for (const r of rs) {
    out.changes.push(...r.changes);
    if (r.caret) out.caret = r.caret;
  }
  return out;
}

/** Section index of the caret (body: from its top-level block; header/footer: the caret page's section). */
export function caretSection(ed: DocxEditor): number {
  const doc = ed.doc;
  const sel = ed.sel;
  if (!doc || !sel) return 0;
  if (partOf(doc, sel.focus.para) !== 'body') return ed.engine?.pages[ed.selPage]?.section ?? 0;
  const { index } = topLevel(doc, sel.focus.para);
  const spans = sections(doc);
  const i = spans.findIndex((s) => index >= s.start && index <= s.end);
  return i < 0 ? spans.length - 1 : i;
}

export interface PageSetup {
  paper: string;
  /** Twips (used when paper is 'custom'). */
  w: number;
  h: number;
  landscape: boolean;
  margins: { top: number; right: number; bottom: number; left: number };
  titlePg: boolean;
}

export function readSetup(s: Section): PageSetup {
  const g = pageGeometry(s);
  const landscape = s.pgSz?.orient === 'landscape' || g.width > g.height;
  const sw = Math.min(g.width, g.height);
  const sh = Math.max(g.width, g.height);
  const paper = PAPER.find((p) => Math.abs(p.w - sw) < 30 && Math.abs(p.h - sh) < 30)?.id ?? 'custom';
  return { paper, w: sw, h: sh, landscape, margins: { top: g.top, right: g.right, bottom: g.bottom, left: g.left }, titlePg: !!s.titlePg };
}

/** Apply a page setup to sections (all when `all`), as one undoable edit. */
export function applySetup(ed: DocxEditor, setup: PageSetup, all: boolean): boolean {
  const doc = ed.doc;
  if (!doc || !ed.isEditable()) return false;
  const spans = sections(doc);
  const targets = all ? spans.map((_, i) => i) : [caretSection(ed)];
  const paper = PAPER.find((p) => p.id === setup.paper);
  const sw = paper?.w ?? setup.w;
  const sh = paper?.h ?? setup.h;
  const rs: EditResult[] = [];
  for (const i of targets) {
    const s = spans[i].section;
    const pgSz: Section['pgSz'] = { w: setup.landscape ? sh : sw, h: setup.landscape ? sw : sh };
    if (setup.landscape) pgSz.orient = 'landscape';
    const pgMar = { ...(s.pgMar ?? { header: 720, footer: 720, gutter: 0 }), ...setup.margins };
    const patch: Partial<Section> = { pgSz, pgMar };
    if (setup.titlePg) patch.titlePg = true;
    else if (s.titlePg) patch.titlePg = false;
    rs.push(setSectionProps(doc, i, patch));
  }
  return ed.apply(combine(rs), { label: 'Page setup', caret: ed.sel?.focus });
}

// ------------------------------------------------------------------ dialog

const IN = 1440;
const CM = 1440 / 2.54;

function metric(): boolean {
  const lang = typeof navigator !== 'undefined' ? navigator.language : 'en-US';
  return !/^en-(US|CA)|^es-(MX|US)/i.test(lang);
}

export function openPageSetup(ed: DocxEditor): HTMLElement | null {
  const doc = ed.doc;
  if (!doc || !ed.isEditable()) return null;
  ed.app.querySelector('.snx-docx-pagesetup')?.remove();
  const t = (s: string): string => ed.tr(s);
  const spans = sections(doc);
  const cur = readSetup(spans[caretSection(ed)].section);
  const unit = metric() ? CM : IN;
  const uLabel = unit === CM ? t('cm') : t('in');
  const fmt = (tw: number): string => String(Math.round((tw / unit) * 100) / 100);

  const paper = h('select', { 'data-testid': 'docx-ps-paper', 'aria-label': t('Paper size') });
  for (const p of PAPER) paper.append(h('option', { value: p.id }, t(p.label)));
  if (cur.paper === 'custom') paper.append(h('option', { value: 'custom' }, t('Custom')));
  paper.value = cur.paper;
  const orient = h('select', { 'data-testid': 'docx-ps-orient', 'aria-label': t('Orientation') },
    h('option', { value: 'portrait' }, t('Portrait')), h('option', { value: 'landscape' }, t('Landscape')));
  orient.value = cur.landscape ? 'landscape' : 'portrait';
  const num = (id: string, v: number, label: string): HTMLInputElement =>
    h('input', { type: 'number', step: '0.1', min: '0', value: fmt(v), 'data-testid': 'docx-ps-' + id, 'aria-label': t(label) });
  const top = num('top', cur.margins.top, 'Top margin');
  const bottom = num('bottom', cur.margins.bottom, 'Bottom margin');
  const left = num('left', cur.margins.left, 'Left margin');
  const right = num('right', cur.margins.right, 'Right margin');
  const first = h('input', { type: 'checkbox', checked: cur.titlePg, 'data-testid': 'docx-ps-first' });
  const scope = h('select', { 'data-testid': 'docx-ps-scope', 'aria-label': t('Apply to') },
    h('option', { value: 'all' }, t('Whole document')), h('option', { value: 'section' }, t('This section')));
  const ok = h('button', { type: 'button', class: 'snx-tb-btn snx-docx-primary', 'data-testid': 'docx-ps-ok' }, t('OK'));
  const cancel = h('button', { type: 'button', class: 'snx-tb-btn', 'data-testid': 'docx-ps-cancel' }, t('Cancel'));
  const field = (label: string, input: HTMLElement): HTMLElement => h('label', {}, t(label), input);
  const dlg = h('div', { class: 'snx-dialog snx-docx-pagesetup', role: 'dialog', 'aria-label': t('Page setup'), 'data-testid': 'docx-page-setup' },
    h('div', { class: 'snx-docx-dlg-title' }, t('Page setup')),
    h('div', { class: 'snx-docx-dlg-grid' }, field('Paper size', paper), field('Orientation', orient)),
    h('div', { class: 'snx-docx-dlg-sub' }, `${t('Margins')} (${uLabel})`),
    h('div', { class: 'snx-docx-dlg-grid' }, field('Top', top), field('Bottom', bottom), field('Left', left), field('Right', right)),
    h('label', { class: 'snx-docx-dlg-check' }, first, t('Different first page')),
    spans.length > 1 ? field('Apply to', scope) : null,
    h('div', { class: 'snx-docx-dlg-buttons' }, cancel, ok));
  const close = (): void => {
    dlg.remove();
    ed.focus();
  };
  const tw = (i: HTMLInputElement, fallback: number): number => {
    const v = parseFloat(i.value);
    return Number.isFinite(v) && v >= 0 ? Math.round(v * unit) : fallback;
  };
  ok.addEventListener('click', () => {
    const setup: PageSetup = {
      paper: paper.value,
      w: cur.w,
      h: cur.h,
      landscape: orient.value === 'landscape',
      margins: { top: tw(top, cur.margins.top), bottom: tw(bottom, cur.margins.bottom), left: tw(left, cur.margins.left), right: tw(right, cur.margins.right) },
      titlePg: first.checked,
    };
    close();
    applySetup(ed, setup, spans.length === 1 || scope.value === 'all');
  });
  cancel.addEventListener('click', close);
  dlg.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Enter') ok.click();
    else if (e.key === 'Escape') close();
  });
  ed.app.append(dlg);
  paper.focus();
  return dlg;
}
