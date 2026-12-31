/**
 * Find & Replace panel (Ctrl+F / Ctrl+H). Uses the viewer's search and highlight state; the current match becomes
 * the editor selection, so Replace acts on what the user sees. Replace all is a single undo step.
 */
import { h } from '../../core/dom';
import type { Pos } from '../model';
import { comparePos, getParagraph, paragraphText } from '../model';
import { partOf } from '../layout';
import { combine, isEmptyResult, replaceRange } from './commands';
import type { DocxEditor } from './editor';

export class FindReplacePanel {
  readonly el: HTMLElement;
  private query: HTMLInputElement;
  private repl: HTMLInputElement;
  private matchCase: HTMLInputElement;
  private whole: HTMLInputElement;
  private count: HTMLElement;
  private timer: ReturnType<typeof setTimeout> | null = null;

  constructor(private ed: DocxEditor) {
    const t = (s: string): string => ed.tr(s);
    this.query = h('input', { type: 'search', placeholder: t('Find'), 'aria-label': t('Find'), 'data-testid': 'docx-fr-find' });
    this.repl = h('input', { type: 'text', placeholder: t('Replace with'), 'aria-label': t('Replace with'), 'data-testid': 'docx-fr-replace' });
    this.matchCase = h('input', { type: 'checkbox', 'data-testid': 'docx-fr-case' });
    this.whole = h('input', { type: 'checkbox', 'data-testid': 'docx-fr-word' });
    this.count = h('span', { class: 'snx-docx-fr-count', 'data-testid': 'docx-fr-count', 'aria-live': 'polite' });
    const btn = (label: string, id: string, run: () => void, cls = ''): HTMLButtonElement => {
      const b = h('button', { type: 'button', class: 'snx-tb-btn ' + cls, 'data-testid': id, title: t(label) }, t(label));
      b.addEventListener('mousedown', (e) => e.preventDefault());
      b.addEventListener('click', run);
      return b;
    };
    const close = btn('Close', 'docx-fr-close', () => this.close());
    close.textContent = '×';
    this.el = h(
      'div',
      { class: 'snx-dialog snx-docx-fr', 'data-testid': 'docx-find', role: 'dialog', 'aria-label': t('Find and replace') },
      h('div', { class: 'snx-docx-fr-row' }, this.query, btn('Previous', 'docx-fr-prev', () => this.step(-1)), btn('Next', 'docx-fr-next', () => this.step(1)), this.count, close),
      h(
        'div',
        { class: 'snx-docx-fr-row snx-edit-only snx-docx-fr-repl' },
        this.repl,
        btn('Replace', 'docx-fr-replace-one', () => this.replaceOne()),
        btn('Replace all', 'docx-fr-replace-all', () => this.replaceAll())
      ),
      h(
        'div',
        { class: 'snx-docx-fr-row snx-docx-fr-opts' },
        h('label', {}, this.matchCase, t('Match case')),
        h('label', {}, this.whole, t('Whole words'))
      )
    );
    this.el.hidden = true;
    this.query.addEventListener('input', () => {
      if (this.timer) clearTimeout(this.timer);
      this.timer = setTimeout(() => this.search(), 120);
    });
    this.matchCase.addEventListener('change', () => this.search());
    this.whole.addEventListener('change', () => this.search());
    this.el.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') this.close();
      else if (e.key === 'Enter' && e.target === this.query) {
        e.preventDefault();
        this.step(e.shiftKey ? -1 : 1);
      } else if (e.key === 'Enter' && e.target === this.repl) {
        e.preventDefault();
        this.replaceOne();
      }
    });
    ed.app.append(this.el);
  }

  isOpen(): boolean {
    return !this.el.hidden;
  }

  open(replace: boolean): void {
    const ed = this.ed;
    this.el.hidden = false;
    this.el.classList.toggle('with-replace', replace || this.el.classList.contains('with-replace'));
    const r = ed.range();
    if (r && r[0].para === r[1].para && r[0].offset < r[1].offset && ed.doc) {
      const s = paragraphSlice(ed, r[0], r[1]);
      if (s && !/[\n\t\ufffc]/.test(s)) this.query.value = s;
    }
    (replace ? this.repl : this.query).focus();
    this.query.select();
    if (this.query.value) this.search();
  }

  close(): void {
    if (this.el.hidden) return;
    this.el.hidden = true;
    this.ed.find('');
    this.ed.focus();
  }

  private opts(): { caseSensitive: boolean; wholeWord: boolean } {
    return { caseSensitive: this.matchCase.checked, wholeWord: this.whole.checked };
  }

  /** Run the search; the current match is the first at/after the caret. */
  search(): number {
    const ed = this.ed;
    if (this.timer) clearTimeout(this.timer);
    this.timer = null;
    const n = ed.find(this.query.value, this.opts());
    if (n && ed.sel && ed.doc && partOf(ed.doc, ed.sel.focus.para) === 'body') {
      const at = ed.range()![0];
      const ms = ed.find_.matches;
      let lo = 0;
      let hi = ms.length;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (comparePos(ed.doc, { para: ms[mid].para, offset: ms[mid].from }, at) < 0) lo = mid + 1;
        else hi = mid;
      }
      ed.find_.current = lo % ms.length;
      ed.view?.refreshOverlays();
    }
    this.selectCurrent();
    return n;
  }

  private selectCurrent(): void {
    const ed = this.ed;
    const m = ed.find_.matches[ed.find_.current];
    const n = ed.find_.matches.length;
    this.count.textContent = this.query.value ? (n ? `${ed.find_.current + 1} / ${n}` : ed.tr('No matches')) : '';
    if (!m) return;
    ed.setSelection({ para: m.para, offset: m.from }, { para: m.para, offset: m.to }, { scroll: true });
  }

  step(dir: 1 | -1): void {
    const ed = this.ed;
    if (!ed.find_.matches.length) {
      this.search();
      return;
    }
    ed.findStep(dir);
    this.selectCurrent();
  }

  /** Replace the current match (if it is selected) and go to the next. */
  replaceOne(): void {
    const ed = this.ed;
    if (!ed.isEditable() || !ed.doc) return;
    const m = ed.find_.matches[ed.find_.current];
    if (!m) return void this.search();
    const r = ed.range();
    const selected = r && r[0].para === m.para && r[0].offset === m.from && r[1].para === m.para && r[1].offset === m.to;
    if (!selected) return this.selectCurrent();
    ed.apply(replaceRange(ed.doc, m.para, m.from, m.to, this.repl.value), { label: 'Replace' });
    this.search();
  }

  replaceAll(): number {
    const ed = this.ed;
    if (!ed.isEditable() || !ed.doc) return 0;
    if (!ed.find(this.query.value, this.opts())) return 0;
    const doc = ed.doc;
    const text = this.repl.value;
    const ms = ed.find_.matches;
    // Last to first so earlier offsets in the same paragraph stay valid.
    const parts = [];
    for (let i = ms.length - 1; i >= 0; i--) parts.push(replaceRange(doc, ms[i].para, ms[i].from, ms[i].to, text));
    // A match in wording drawn for a mark stays: its own Replace says why.
    ed.apply(combine(...parts.filter((r) => !r.met)), { label: 'Replace all' });
    ed.find(this.query.value, this.opts());
    // With tracking on, a match that is already struck is left as it is and is not counted.
    const done = parts.filter((r) => !isEmptyResult(r)).length;
    this.count.textContent = ed.tr('Replaced') + ' ' + done;
    return done;
  }

  /** Programmatic API (tests / hosts). */
  set(query: string, replacement = '', opts: { caseSensitive?: boolean; wholeWord?: boolean } = {}): void {
    this.query.value = query;
    this.repl.value = replacement;
    this.matchCase.checked = !!opts.caseSensitive;
    this.whole.checked = !!opts.wholeWord;
  }
}

function paragraphSlice(ed: DocxEditor, a: Pos, b: Pos): string {
  return paragraphText(getParagraph(ed.doc!, a.para)).slice(a.offset, b.offset);
}
