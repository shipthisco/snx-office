/**
 * Document-level tools: header/footer editing and creation, page numbers, page setup, review (comments, tracked
 * changes), navigation pane, word count, ruler and export. Adds one toolbar group; the work lives in the modules
 * it calls.
 */
import { download } from '../../core/dom';
import type { EditResult, FieldInline, Inline, Pos, RunProps } from '../model';
import {
  addHeaderFooter, headerFooterType, insertInlines, paragraphLength, paragraphs, sections, setParagraphProps, splitParagraph, getContainer,
} from '../model';
import { partOf } from '../layout';
import type { DocxEditor } from './editor';
import { openPageSetup } from './page-setup';
import { combine, typingProps } from './commands';

const svg = (d: string): string =>
  `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round">${d}</svg>`;
const I = {
  setup: svg('<rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M5 4.5h6M5 11.5h6" stroke-dasharray="1.5 1.5"/>'),
  header: svg('<rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M5 4h6" stroke-width="2.2"/><path d="M5 8h6M5 10.5h6"/>'),
  footer: svg('<rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M5 5h6M5 7.5h6"/><path d="M5 12h6" stroke-width="2.2"/>'),
  nav: svg('<rect x="1.5" y="2.5" width="13" height="11" rx="1"/><path d="M6 2.5v11M3 5h1.5M3 7.5h1.5M3 10h1.5"/>'),
  ruler: svg('<rect x="1.5" y="5" width="13" height="6" rx="1"/><path d="M4 5v2.5M6.5 5v1.5M9 5v2.5M11.5 5v1.5"/>'),
  comments: svg('<path d="M2.5 3h11v7.5H7L4 13v-2.5H2.5z"/>'),
  count: svg('<path d="M2 4h5M2 8h7M2 12h4M11 3v10M9 5l2-2 2 2"/>'),
};

const field = (instr: string, props: RunProps, shown: string): FieldInline => ({
  type: 'field', simple: true, instr: ` ${instr} `, props, result: [{ type: 'text', props, text: shown }],
});

export class DocTools {
  private group: HTMLElement;

  constructor(private ed: DocxEditor) {
    const tb = ed.toolbar;
    tb.group([
      { id: 'page-setup', label: 'Page setup', icon: I.setup, run: () => openPageSetup(ed) },
      { id: 'header', label: 'Edit header', icon: I.header, run: () => this.editHeaderFooter('header') },
      { id: 'footer', label: 'Edit footer', icon: I.footer, run: () => this.editHeaderFooter('footer') },
      {
        id: 'page-number',
        label: 'Page number',
        width: 118,
        options: [
          { value: '', label: 'Page number…' },
          { value: 'footer:n', label: 'Bottom of page: 1' },
          { value: 'footer:nm', label: 'Bottom of page: Page 1 of N' },
          { value: 'header:n', label: 'Top of page: 1' },
          { value: 'cursor:n', label: 'At cursor: 1' },
          { value: 'cursor:nm', label: 'At cursor: Page 1 of N' },
        ],
        run: (v) => {
          tb.setValue('page-number', '');
          const [where, fmt] = v.split(':');
          if (where) this.insertPageNumber(where as 'header' | 'footer' | 'cursor', fmt === 'nm');
        },
      },
    ]);
    this.group = tb.el.lastElementChild as HTMLElement;
    this.group.classList.add('snx-edit-only');
    tb.group([
      {
        id: 'review',
        label: 'Tracked changes',
        width: 128,
        options: [
          { value: '', label: 'Tracked changes…' },
          { value: 'accept', label: 'Accept all changes' },
          { value: 'reject', label: 'Reject all changes' },
        ],
        run: (v) => {
          tb.setValue('review', '');
          if (v === 'accept' || v === 'reject') {
            const n = ed.review.revisionCount();
            if (!n) ed.emitter.emit('error', { message: ed.tr('There are no tracked changes in this document.') });
            else ed.review.resolveAll(v);
          }
        },
      },
    ]);
    (tb.el.lastElementChild as HTMLElement).classList.add('snx-edit-only');
    const reviewGroup = tb.el.lastElementChild as HTMLElement;
    tb.group([
      { id: 'comments', label: 'Show comments', icon: I.comments, toggle: true, run: () => this.toggleComments() },
      { id: 'nav', label: 'Navigation pane', icon: I.nav, toggle: true, run: () => ed.navPane.toggle() },
      { id: 'ruler', label: 'Ruler', icon: I.ruler, toggle: true, run: () => ed.ruler.toggle() },
      { id: 'word-count', label: 'Word count', icon: I.count, run: () => ed.navPane.openWordCount() },
      {
        id: 'export',
        label: 'Export',
        width: 96,
        options: [
          { value: '', label: 'Export…' },
          { value: 'pdf', label: 'PDF' },
          { value: 'html', label: 'HTML' },
          { value: 'docx', label: 'Word (.docx)' },
        ],
        run: (v) => {
          tb.setValue('export', '');
          if (v) void this.exportAs(v);
        },
      },
    ]);
    const viewGroup = tb.el.lastElementChild as HTMLElement;
    for (const id of ['page-setup', 'header', 'footer', 'page-number', 'review', 'comments', 'nav', 'ruler', 'word-count', 'export']) {
      tb.get(id)?.setAttribute('data-testid', 'docx-tb-' + id);
    }
    // Keep these before the zoom / print groups and the find bar.
    const zoom = tb.get('zoom-out')?.parentElement;
    if (zoom) for (const g of [this.group, reviewGroup, viewGroup]) tb.el.insertBefore(g, zoom);
  }

  /** Reflect toggles (after a document is shown or a pane is toggled). */
  update(): void {
    const ed = this.ed;
    ed.toolbar.setActive('comments', ed.review.show && ed.review.hasComments());
    ed.toolbar.setDisabled('comments', !ed.review.hasComments());
    ed.toolbar.setActive('nav', ed.navPane.isOpen());
    ed.toolbar.setActive('ruler', ed.ruler.isOn());
  }

  private toggleComments(): void {
    this.ed.review.toggle();
    this.update();
  }

  async exportAs(format: string): Promise<void> {
    const ed = this.ed;
    const base = (ed.options.fileName ?? 'document.docx').replace(/\.docx$/i, '');
    try {
      const out = await ed.export(format);
      const mime = format === 'pdf' ? 'application/pdf' : format === 'html' ? 'text/html' : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
      download(out, `${base}.${format}`, mime);
    } catch (cause) {
      ed.emitter.emit('error', { message: ed.tr('Export failed.'), cause });
    }
  }

  // ------------------------------------------------------------------ headers / footers

  /** Page the caret (or the viewport) is on. */
  private page(): number {
    const ed = this.ed;
    const n = ed.engine?.pages.length ?? 0;
    return Math.max(0, Math.min(n - 1, ed.sel ? ed.selPage : ed.currentPage()));
  }

  /** Make sure the page's section has a header/footer part (creating one), returning the edit and the part id. */
  private ensurePart(kind: 'header' | 'footer', page: number): { r: EditResult | null; part: string } | null {
    const ed = this.ed;
    const doc = ed.doc;
    const p = ed.engine?.pages[page];
    if (!doc || !p) return null;
    const existing = p[kind]?.part;
    if (existing) return { r: null, part: existing };
    const span = sections(doc)[p.section];
    if (!span) return null;
    const type = headerFooterType(doc, span.section, p.pageInSection, p.number);
    const r = addHeaderFooter(doc, kind, p.section, type);
    return { r, part: r.part.id };
  }

  /** Enter the header/footer of the caret's page (creating it if the section has none). */
  editHeaderFooter(kind: 'header' | 'footer'): void {
    const ed = this.ed;
    if (!ed.isEditable() || !ed.doc) return;
    const page = this.page();
    const got = this.ensurePart(kind, page);
    if (!got) return;
    const first = [...paragraphs(getContainer(ed.doc, got.part).blocks)][0];
    if (!first) return;
    const caret: Pos = { para: first.id, offset: 0 };
    ed.selPage = page;
    if (got.r) ed.apply(got.r, { caret, label: kind === 'header' ? 'Add header' : 'Add footer' });
    else ed.setSelection(caret, caret, { page, scroll: true });
    ed.focus();
  }

  /** Back to the body (Escape in a header/footer). */
  exitHeaderFooter(): boolean {
    const ed = this.ed;
    if (!ed.doc || !ed.sel || partOf(ed.doc, ed.sel.focus.para) === 'body') return false;
    const page = ed.selPage;
    const p = ed.engine?.pages[page];
    if (!p) return false;
    const pos = ed.hitPage(page, p.left + 1, p.top + 1, 'body');
    if (pos) ed.setSelection(pos, pos, { page, scroll: true });
    return true;
  }

  /** Insert a PAGE (or "Page X of Y") field at the caret, or centred at the bottom/top of every page. */
  insertPageNumber(where: 'header' | 'footer' | 'cursor', ofTotal: boolean): void {
    const ed = this.ed;
    const doc = ed.doc;
    if (!ed.isEditable() || !doc || !ed.sel) return;
    const rs: EditResult[] = [];
    let pos: Pos;
    let center = false;
    if (where === 'cursor') {
      pos = ed.range()![0];
    } else {
      const page = this.page();
      const got = this.ensurePart(where, page);
      if (!got) return;
      if (got.r) rs.push(got.r);
      const ps = [...paragraphs(getContainer(doc, got.part).blocks)];
      const last = ps[ps.length - 1];
      const len = paragraphLength(last);
      if (len === 0) pos = { para: last.id, offset: 0 };
      else {
        const sp = splitParagraph(doc, { para: last.id, offset: len });
        rs.push(sp);
        pos = sp.caret!;
      }
      center = true;
      ed.selPage = page;
    }
    const props = typingProps(doc, pos, ed.pending);
    const items: Inline[] = ofTotal
      ? [{ type: 'text', props, text: ed.tr('Page') + ' ' }, field('PAGE', props, '1'), { type: 'text', props, text: ' ' + ed.tr('of') + ' ' }, field('NUMPAGES', props, '1')]
      : [field('PAGE', props, '1')];
    const ins = insertInlines(doc, pos, items);
    rs.push(ins);
    if (center) rs.push(setParagraphProps(doc, [pos.para], { jc: 'center' }));
    ed.apply(combine(...rs), { caret: ins.caret, label: 'Insert page number' });
    ed.focus();
  }
}

