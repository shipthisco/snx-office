/**
 * Navigation pane (document outline from heading paragraphs; click to jump) and the word count dialog.
 * The outline is rebuilt only while the pane is open, after edits pause (O(paragraphs), resolver-cached).
 */
import { h } from '../../core/dom';
import type { Block, DocxDocument, Paragraph } from '../model';
import { paragraphsInRange, plainText } from '../model';
import type { StyleResolver } from '../model';
import type { DocxEditor } from './editor';
import { isCollapsed, selRange } from './commands';

export interface Heading {
  para: string;
  level: number;
  text: string;
}

const HEADING_ID = /^heading\s?([1-9])$/i;

function headingLevel(res: StyleResolver, doc: DocxDocument, p: Paragraph): number {
  const rp = res.paragraph(p.props);
  if (rp.outlineLvl != null && rp.outlineLvl >= 0 && rp.outlineLvl < 9) return rp.outlineLvl;
  const st = doc.styles.styles.get(rp.styleId);
  const m = HEADING_ID.exec(rp.styleId) ?? (st?.name ? HEADING_ID.exec(st.name) : null);
  return m ? Number(m[1]) - 1 : -1;
}

/** Headings of the body (top level and inside content controls; not inside tables), in order. */
export function outline(doc: DocxDocument, res: StyleResolver): Heading[] {
  const out: Heading[] = [];
  const walk = (blocks: Block[]): void => {
    for (const b of blocks) {
      if (b.type === 'wrap') walk(b.blocks);
      if (b.type !== 'p') continue;
      const lvl = headingLevel(res, doc, b);
      if (lvl < 0) continue;
      const text = plainText(b.inlines).trim();
      if (text) out.push({ para: b.id, level: lvl, text });
    }
  };
  walk(doc.body.blocks);
  return out;
}

export interface Counts {
  pages: number;
  words: number;
  chars: number;
  charsNoSpaces: number;
  paragraphs: number;
  lines: number;
}

/** Statistics of the whole body, or of the selection. */
export function countStats(ed: DocxEditor, selection: boolean): Counts {
  const doc = ed.doc!;
  const engine = ed.engine!;
  const c: Counts = { pages: 0, words: 0, chars: 0, charsNoSpaces: 0, paragraphs: 0, lines: 0 };
  let paras: Paragraph[];
  let from: { para: string; offset: number } | null = null;
  let to: { para: string; offset: number } | null = null;
  if (selection && ed.sel) {
    [from, to] = selRange(doc, ed.sel);
    paras = paragraphsInRange(doc, from, to);
  } else {
    paras = [];
    const all = (blocks: Block[]): void => {
      for (const b of blocks) {
        if (b.type === 'p') paras.push(b);
        else if (b.type === 'tbl') for (const r of b.rows) for (const cell of r.cells) all(cell.blocks);
        else if (b.type === 'wrap') all(b.blocks);
      }
    };
    all(doc.body.blocks);
  }
  const ids = new Set<string>();
  for (const p of paras) {
    let text = plainText(p.inlines);
    if (from && to) {
      const a = p.id === from.para ? from.offset : 0;
      const b = p.id === to.para ? to.offset : text.length;
      text = text.slice(a, b);
    }
    ids.add(p.id);
    if (text.trim()) c.paragraphs++;
    c.chars += text.length;
    c.charsNoSpaces += text.replace(/\s/g, '').length;
    const w = text.match(/\S+/g);
    if (w) c.words += w.length;
  }
  if (!selection) {
    engine.layoutAll();
    c.pages = engine.pages.length;
    for (const p of engine.pages) c.lines += p.lines.length;
  } else {
    for (const p of engine.pages) for (const pl of p.lines) if (ids.has(pl.pl.para.id)) c.lines++;
  }
  return c;
}

export class NavPane {
  readonly el: HTMLElement;
  private list: HTMLElement;
  private open = false;
  private timer: ReturnType<typeof setTimeout> | null = null;

  constructor(private ed: DocxEditor) {
    const t = (s: string): string => ed.tr(s);
    this.list = h('div', { class: 'snx-docx-nav-list', role: 'tree', 'aria-label': t('Headings') });
    const close = h('button', { type: 'button', class: 'snx-tb-btn', title: t('Close'), 'aria-label': t('Close'), 'data-testid': 'docx-nav-close' }, '×');
    close.addEventListener('click', () => this.toggle(false));
    this.el = h('div', { class: 'snx-docx-nav', 'data-testid': 'docx-nav', hidden: true },
      h('div', { class: 'snx-docx-nav-head' }, h('span', {}, t('Navigation')), close), this.list);
    ed.root.append(this.el);
    ed.on('change', () => {
      if (!this.open) return;
      if (this.timer) clearTimeout(this.timer);
      this.timer = setTimeout(() => this.refresh(), 400);
    });
  }

  isOpen(): boolean {
    return this.open;
  }

  toggle(on = !this.open): void {
    this.open = on;
    this.el.hidden = !on;
    this.ed.root.classList.toggle('snx-docx-navopen', on);
    if (on) this.refresh();
    this.ed.tools.update();
    this.ed.ruler.schedule();
  }

  refresh(): void {
    const ed = this.ed;
    if (!ed.doc || !ed.engine) return;
    const t = (s: string): string => ed.tr(s);
    const items = outline(ed.doc, ed.engine.resolver);
    if (!items.length) {
      this.list.replaceChildren(h('div', { class: 'snx-docx-nav-empty' }, t('No headings. Apply a Heading style to text to see it here.')));
      return;
    }
    this.list.replaceChildren(
      ...items.map((it) => {
        const b = h('button', { type: 'button', class: 'snx-docx-nav-item', role: 'treeitem', 'data-testid': 'docx-nav-item', title: it.text }, it.text);
        b.style.paddingLeft = 8 + it.level * 14 + 'px';
        if (it.level === 0) b.classList.add('top');
        b.addEventListener('click', () => this.jump(it.para));
        return b;
      })
    );
  }

  private jump(para: string): void {
    const ed = this.ed;
    if (!ed.doc?.index.blocks.has(para)) return this.refresh();
    const pos = { para, offset: 0 };
    ed.setSelection(pos, pos, { scroll: true });
    // Put the heading near the top of the viewport.
    const line = ed.caretLine();
    const view = ed.view;
    const box = line ? view?.pageBox(line.page) : null;
    if (line && view && box) view.scroll.scrollTop = Math.max(0, (box.top + line.pl.y - 24) * view.getZoom());
    ed.focus();
  }

  // ------------------------------------------------------------------ word count

  openWordCount(): HTMLElement | null {
    const ed = this.ed;
    if (!ed.doc || !ed.engine) return null;
    ed.app.querySelector('.snx-docx-wordcount')?.remove();
    const t = (s: string): string => ed.tr(s);
    const sel = !!ed.sel && !isCollapsed(ed.sel);
    const c = countStats(ed, sel);
    const row = (label: string, v: number, id: string): HTMLElement =>
      h('tr', {}, h('th', {}, t(label)), h('td', { 'data-testid': 'docx-wc-' + id }, v.toLocaleString()));
    const ok = h('button', { type: 'button', class: 'snx-tb-btn snx-docx-primary', 'data-testid': 'docx-wc-close' }, t('Close'));
    const dlg = h('div', { class: 'snx-dialog snx-docx-wordcount', role: 'dialog', 'aria-label': t('Word count'), 'data-testid': 'docx-word-count' },
      h('div', { class: 'snx-docx-dlg-title' }, t(sel ? 'Word count (selection)' : 'Word count')),
      h('table', {},
        sel ? null : row('Pages', c.pages, 'pages'),
        row('Words', c.words, 'words'),
        row('Characters (no spaces)', c.charsNoSpaces, 'chars-nospace'),
        row('Characters (with spaces)', c.chars, 'chars'),
        row('Paragraphs', c.paragraphs, 'paragraphs'),
        row('Lines', c.lines, 'lines')),
      h('div', { class: 'snx-docx-dlg-buttons' }, ok));
    const close = (): void => {
      dlg.remove();
      ed.focus();
    };
    ok.addEventListener('click', close);
    dlg.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape' || e.key === 'Enter') close();
    });
    ed.app.append(dlg);
    ok.focus();
    return dlg;
  }
}
