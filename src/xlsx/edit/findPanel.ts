/**
 * Find & Replace panel (Ctrl+F / Ctrl+H). Matches are computed once per query over the existing cells
 * (row-major) and cached until the sheet changes, so "Find next" is a binary search, not a rescan.
 * Replace edits the cell's input text (formula or constant) and goes through the normal typing path,
 * so numbers stay numbers; "Replace all" is one undo step.
 */
import { h } from '../../core/dom';
import { T_BLANK, T_BOOL, T_NUM, T_STR, type Sheet, type Workbook } from '../model';
import { editText } from '../view/text';
import { formatCell } from '../view/cellCache';

type T = (s: string) => string;

export interface FindOptions {
  matchCase: boolean;
  wholeCell: boolean;
}

export interface FindHit {
  sheet: number;
  row: number;
  col: number;
}

/** Does the cell match? Formulas match on their text, constants on the input text or what is displayed. */
export function cellMatches(sheet: Sheet, r: number, c: number, q: string, o: FindOptions, date1904: boolean): boolean {
  const texts = [editText(sheet, r, c, date1904)];
  if (sheet.cells.formulaId(r, c) === 0) texts.push(formatCell(sheet, r, c, date1904).text);
  const qq = o.matchCase ? q : q.toLowerCase();
  for (let t of texts) {
    if (!o.matchCase) t = t.toLowerCase();
    if (o.wholeCell ? t === qq : t.includes(qq)) return true;
  }
  return false;
}

/**
 * All matches of a sheet, row-major. Hot path for big sheets (1M cells): shared strings are tested once per
 * string id, General integers are tested on their digits without formatting, other numbers are memoised per
 * (format, value). Anything unusual (formulas, dates, quote prefixes, custom formats) uses cellMatches.
 */
export function findAll(sheet: Sheet, q: string, o: FindOptions, date1904: boolean): { row: number; col: number }[] {
  const out: { row: number; col: number }[] = [];
  if (!q) return out;
  const qq = o.matchCase ? q : q.toLowerCase();
  const test = (t: string): boolean => {
    const x = o.matchCase ? t : t.toLowerCase();
    return o.wholeCell ? x === qq : x.includes(qq);
  };
  const styles = sheet.ctx.styles;
  // Per format: 0 = General, 1 = '@' (text), 2 = anything else (or a quote prefix).
  const kindOf = new Map<number, number>();
  const kind = (xf: number): number => {
    let k = kindOf.get(xf);
    if (k === undefined) {
      const st = styles.resolve(xf);
      k = st.quotePrefix ? 2 : st.numFmt === 'General' ? 0 : st.numFmt === '@' ? 1 : 2;
      kindOf.set(xf, k);
    }
    return k;
  };
  const strMemo = new Map<number, boolean>();
  const boolHit = [test('FALSE'), test('TRUE')];
  const numMemo = new Map<string, boolean>();
  sheet.cells.forEachRowMajor((r, c, b, i) => {
    const t = b.t[i]!;
    if (t <= T_BLANK) return;
    const xf = b.s && b.s[i] ? b.s[i]! : sheet.getStyle(r, c);
    let hit: boolean;
    if (b.f !== null && b.f[i]! !== 0) hit = cellMatches(sheet, r, c, q, o, date1904);
    else if (t === T_STR && kind(xf) <= 1) {
      const id = b.n[i]!;
      let m = strMemo.get(id);
      if (m === undefined) strMemo.set(id, (m = test(sheet.valueAt(b, i) as string)));
      hit = m;
    } else if (t === T_NUM) {
      const v = b.n[i]!;
      const k = kind(xf);
      if (k === 0 && Number.isInteger(v) && Math.abs(v) < 1e11) hit = test(String(v));
      else {
        const key = xf + '|' + v;
        let m = numMemo.get(key);
        if (m === undefined) {
          m = cellMatches(sheet, r, c, q, o, date1904);
          if (numMemo.size < 200_000) numMemo.set(key, m);
        }
        hit = m;
      }
    } else if (t === T_BOOL && kind(xf) === 0) hit = b.n[i] ? boolHit[1] : boolHit[0];
    else hit = cellMatches(sheet, r, c, q, o, date1904);
    if (hit) out.push({ row: r, col: c });
  });
  return out;
}

/** Replace occurrences of q in text (case-insensitive unless matchCase). */
export function replaceText(text: string, q: string, rep: string, o: FindOptions): string {
  if (o.wholeCell) return rep;
  const flags = o.matchCase ? 'g' : 'gi';
  return text.replace(new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), flags), () => rep);
}

export interface FindActions {
  wb(): Workbook;
  activeSheet(): number;
  active(): { row: number; col: number };
  select(hit: FindHit): void;
  /** Replace contents of cells with new input texts in one undo step (on the active sheet). */
  replaceCells(cells: { row: number; col: number; text: string }[]): void;
  canEdit(): boolean;
  focusGrid(): void;
}

export class FindPanel {
  readonly el: HTMLDivElement;
  private q: HTMLInputElement;
  private rep: HTMLInputElement;
  private caseBox: HTMLInputElement;
  private wholeBox: HTMLInputElement;
  private scope: HTMLSelectElement;
  private status: HTMLSpanElement;
  private repRow: HTMLDivElement;
  private repToggle!: HTMLButtonElement;
  private cache: { key: string; hits: FindHit[] } | null = null;

  constructor(private host: HTMLElement, private t: T, private a: FindActions) {
    const id = (s: string): string => `xlsx-find-${s}`;
    this.q = h('input', { type: 'text', class: 'snx-xlsx-input', 'data-testid': 'xlsx-find-input', 'aria-label': t('Find what') });
    this.rep = h('input', { type: 'text', class: 'snx-xlsx-input', 'data-testid': 'xlsx-replace-input', 'aria-label': t('Replace with') });
    this.caseBox = h('input', { type: 'checkbox', 'data-testid': id('case') });
    this.wholeBox = h('input', { type: 'checkbox', 'data-testid': id('whole') });
    this.scope = h('select', { class: 'snx-tb-select', 'data-testid': id('scope'), 'aria-label': t('Within') },
      h('option', { value: 'sheet' }, t('Sheet')), h('option', { value: 'book' }, t('Workbook')));
    this.status = h('span', { class: 'snx-xlsx-find-status', 'data-testid': id('status') });
    const btn = (label: string, testid: string, run: () => void, primary = false): HTMLButtonElement => {
      const b = h('button', { type: 'button', class: 'snx-xlsx-btn' + (primary ? ' primary' : ''), 'data-testid': testid }, t(label));
      b.addEventListener('click', run);
      return b;
    };
    this.repRow = h('div', { class: 'snx-xlsx-find-row' },
      h('label', { class: 'snx-xlsx-field' }, h('span', {}, t('Replace with')), this.rep),
      btn('Replace', 'xlsx-replace', () => this.replaceOne()),
      btn('Replace all', 'xlsx-replace-all', () => this.replaceAll()));
    const close = h('button', { type: 'button', class: 'snx-xlsx-close', 'aria-label': t('Close'), 'data-testid': id('close') }, '×');
    close.addEventListener('click', () => this.close());
    this.el = h('div', { class: 'snx-dialog snx-xlsx-find', role: 'dialog', 'aria-label': t('Find and replace'), 'data-testid': 'xlsx-find', style: 'display:none' },
      h('div', { class: 'snx-xlsx-dialog-title' }, t('Find and replace'), close),
      h('div', { class: 'snx-xlsx-find-row' },
        h('label', { class: 'snx-xlsx-field' }, h('span', {}, t('Find what')), this.q),
        btn('Find next', 'xlsx-find-next', () => this.next(1), true),
        btn('Find previous', 'xlsx-find-prev', () => this.next(-1)),
        (this.repToggle = btn('Replace…', 'xlsx-find-show-replace', () => this.showReplace()))),
      this.repRow,
      h('div', { class: 'snx-xlsx-find-row opts' },
        h('label', {}, this.caseBox, ' ', t('Match case')),
        h('label', {}, this.wholeBox, ' ', t('Match entire cell contents')),
        this.scope, this.status));
    this.el.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') this.close();
      else if (e.key === 'Enter' && e.target === this.q) {
        e.preventDefault();
        this.next(e.shiftKey ? -1 : 1);
      } else if (e.key === 'Enter' && e.target === this.rep) {
        e.preventDefault();
        this.replaceOne();
      }
    });
    for (const i of [this.q, this.caseBox, this.wholeBox, this.scope]) i.addEventListener('input', () => (this.cache = null));
    host.append(this.el);
  }

  get isOpen(): boolean {
    return this.el.style.display !== 'none';
  }

  open(replace: boolean, initial?: string): void {
    this.el.style.display = '';
    const rep = replace && this.a.canEdit();
    this.repRow.style.display = rep ? '' : 'none';
    this.repToggle.style.display = rep || !this.a.canEdit() ? 'none' : '';
    if (initial) this.q.value = initial;
    this.el.style.left = Math.max(8, this.host.clientWidth - this.el.offsetWidth - 24) + 'px';
    this.el.style.top = '96px';
    this.q.focus();
    this.q.select();
  }

  /** Reveal the replace row (from a find-only panel). */
  showReplace(): void {
    if (!this.a.canEdit()) return;
    this.repRow.style.display = '';
    this.repToggle.style.display = 'none';
    this.rep.focus();
  }

  close(): void {
    this.el.style.display = 'none';
    this.a.focusGrid();
  }

  private opts(): FindOptions {
    return { matchCase: this.caseBox.checked, wholeCell: this.wholeBox.checked };
  }

  /** Matches for the current query (cached per sheet versions). */
  hits(): FindHit[] {
    const wb = this.a.wb();
    const o = this.opts();
    const book = this.scope.value === 'book';
    const sheets = book ? wb.sheets.map((_, i) => i) : [this.a.activeSheet()];
    const key = [this.q.value, o.matchCase, o.wholeCell, book, this.a.activeSheet(), ...sheets.map((i) => wb.sheets[i]!.version)].join('|');
    if (this.cache?.key === key) return this.cache.hits;
    const hits: FindHit[] = [];
    for (const i of sheets) {
      const s = wb.getSheet(i);
      if (!s || s.kind !== 'worksheet' || s.state !== 'visible') continue;
      for (const p of findAll(s, this.q.value, o, wb.date1904)) hits.push({ sheet: i, ...p });
    }
    this.cache = { key, hits };
    return hits;
  }

  /** Select the next (dir 1) or previous match after the active cell. Returns the match count. */
  next(dir: 1 | -1): number {
    const hits = this.hits();
    if (!hits.length) {
      this.status.textContent = this.q.value ? this.t('No matches') : '';
      return 0;
    }
    const sh = this.a.activeSheet();
    const a = this.a.active();
    const cmp = (x: FindHit): number => x.sheet - sh || x.row - a.row || x.col - a.col;
    let i: number;
    if (dir > 0) {
      i = hits.findIndex((x) => cmp(x) > 0);
      if (i < 0) i = 0;
    } else {
      i = -1;
      for (let k = hits.length - 1; k >= 0; k--) if (cmp(hits[k]!) < 0) { i = k; break; }
      if (i < 0) i = hits.length - 1;
    }
    this.a.select(hits[i]!);
    this.status.textContent = `${i + 1} ${this.t('of')} ${hits.length}`;
    return hits.length;
  }

  private replaceOne(): void {
    if (!this.a.canEdit()) return;
    const wb = this.a.wb();
    const sh = this.a.activeSheet();
    const a = this.a.active();
    const s = wb.getSheet(sh)!;
    const o = this.opts();
    if (s.cells.type(a.row, a.col) > 1 && cellMatches(s, a.row, a.col, this.q.value, o, wb.date1904)) {
      const text = replaceText(editText(s, a.row, a.col, wb.date1904), this.q.value, this.rep.value, o);
      this.a.replaceCells([{ row: a.row, col: a.col, text }]);
      this.cache = null;
    }
    this.next(1);
  }

  /** Replace every match on the active sheet (or workbook scope: active sheet only, like a safe default). */
  replaceAll(): number {
    if (!this.a.canEdit() || !this.q.value) return 0;
    const wb = this.a.wb();
    const sh = this.a.activeSheet();
    const s = wb.getSheet(sh)!;
    const o = this.opts();
    const cells = findAll(s, this.q.value, o, wb.date1904).map((p) => ({ ...p, text: replaceText(editText(s, p.row, p.col, wb.date1904), this.q.value, this.rep.value, o) }));
    if (cells.length) this.a.replaceCells(cells);
    this.cache = null;
    this.status.textContent = `${this.t('Replaced')}: ${cells.length}`;
    return cells.length;
  }

  /** Programmatic search (OfficeEditor.find). */
  search(q: string, o: FindOptions): number {
    this.q.value = q;
    this.caseBox.checked = o.matchCase;
    this.wholeBox.checked = o.wholeCell;
    this.cache = null;
    return this.next(1);
  }
}
