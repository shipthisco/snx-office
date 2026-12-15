/** PDF toolbar: navigation, zoom, rotation, layout, tools, find, print/download/properties. */
import { h } from '../core/dom';
import { Toolbar } from '../core/toolbar';
import type { ZoomMode } from './viewer';

const svg = (d: string) => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
export const ICONS = {
  thumbs: svg('<rect x="4" y="3" width="7" height="8" rx="1"/><rect x="13" y="3" width="7" height="8" rx="1"/><rect x="4" y="13" width="7" height="8" rx="1"/><rect x="13" y="13" width="7" height="8" rx="1"/>'),
  outline: svg('<path d="M8 6h13M8 12h13M8 18h13"/><path d="M3 6h.01M3 12h.01M3 18h.01"/>'),
  prev: svg('<path d="m18 15-6-6-6 6"/>'),
  next: svg('<path d="m6 9 6 6 6-6"/>'),
  zoomOut: svg('<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3M8 11h6"/>'),
  zoomIn: svg('<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3M8 11h6M11 8v6"/>'),
  fitWidth: svg('<path d="M3 12h18M7 8l-4 4 4 4M17 8l4 4-4 4"/>'),
  fitPage: svg('<rect x="5" y="3" width="14" height="18" rx="1"/><path d="M9 12h6M12 9v6"/>'),
  rotCcw: svg('<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/>'),
  rotCw: svg('<path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><path d="M21 3v5h-5"/>'),
  spread: svg('<rect x="2" y="4" width="9" height="16" rx="1"/><rect x="13" y="4" width="9" height="16" rx="1"/>'),
  select: svg('<path d="M9 4h6M12 4v16M9 20h6"/>'),
  hand: svg('<path d="M18 11V6a2 2 0 0 0-4 0v5M14 10V4a2 2 0 0 0-4 0v6M10 10.5V6a2 2 0 0 0-4 0v8"/><path d="M18 8a2 2 0 1 1 4 0v6a8 8 0 0 1-8 8h-2c-2.8 0-4.5-.9-6-2.4l-3.6-3.6a2 2 0 0 1 2.8-2.8L7 15"/>'),
  print: svg('<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>'),
  download: svg('<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M7 10l5 5 5-5M12 15V3"/>'),
  info: svg('<circle cx="12" cy="12" r="10"/><path d="M12 16v-4M12 8h.01"/>'),
  up: svg('<path d="m18 15-6-6-6 6"/>'),
  down: svg('<path d="m6 9 6 6 6-6"/>'),
};

export interface ToolbarActions {
  toggleThumbs(): void;
  toggleOutline(): void;
  prevPage(): void;
  nextPage(): void;
  goToPage(n: number): void;
  zoomIn(): void;
  zoomOut(): void;
  setZoom(value: string): void;
  rotate(dir: 1 | -1): void;
  toggleSpread(): void;
  setTool(tool: 'select' | 'hand'): void;
  search(query: string, opts: { caseSensitive: boolean; wholeWord: boolean }, again: boolean): void;
  searchPrev(): void;
  searchNext(): void;
  print(): void;
  download(): void;
  properties(): void;
}

export const ZOOM_PRESETS: { value: string; label: string }[] = [
  { value: 'auto', label: 'Automatic' },
  { value: 'page-width', label: 'Page width' },
  { value: 'page-fit', label: 'Whole page' },
  { value: '0.5', label: '50%' },
  { value: '0.75', label: '75%' },
  { value: '1', label: '100%' },
  { value: '1.25', label: '125%' },
  { value: '1.5', label: '150%' },
  { value: '2', label: '200%' },
  { value: '3', label: '300%' },
  { value: '4', label: '400%' },
];

export class PdfToolbar {
  readonly tb: Toolbar;
  readonly pageInput: HTMLInputElement;
  readonly pageCount: HTMLSpanElement;
  readonly searchInput: HTMLInputElement;
  readonly searchCount: HTMLSpanElement;
  private caseBtn: HTMLButtonElement;
  private wordBtn: HTMLButtonElement;
  private customOpt: HTMLOptionElement;
  private searchTimer = 0;
  private lastQuery = '';

  constructor(t: (s: string) => string, private a: ToolbarActions) {
    const tb = (this.tb = new Toolbar(t));
    tb.group([
      { id: 'thumbs', label: 'Page thumbnails', icon: ICONS.thumbs, toggle: true, run: a.toggleThumbs },
      { id: 'outline', label: 'Document outline', icon: ICONS.outline, toggle: true, run: a.toggleOutline },
    ]);
    tb.group([
      { id: 'prev', label: 'Previous page', icon: ICONS.prev, run: a.prevPage },
      { id: 'next', label: 'Next page', icon: ICONS.next, run: a.nextPage },
    ]);
    // Page number field sits between prev and next.
    this.pageInput = h('input', {
      type: 'text',
      inputmode: 'numeric',
      class: 'snx-pdf-page-input',
      'data-testid': 'pdf-page-input',
      'aria-label': t('Page number'),
      value: '1',
    });
    this.pageCount = h('span', { class: 'snx-pdf-page-count', 'data-testid': 'pdf-page-count' }, '/ 0');
    this.pageInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        const n = parseInt(this.pageInput.value, 10);
        if (Number.isFinite(n)) a.goToPage(n);
        this.pageInput.select();
      }
    });
    this.pageInput.addEventListener('focus', () => this.pageInput.select());
    this.pageInput.addEventListener('change', () => {
      const n = parseInt(this.pageInput.value, 10);
      if (Number.isFinite(n)) a.goToPage(n);
    });
    tb.get('next')!.before(this.pageInput, this.pageCount);

    tb.group([
      { id: 'zoomOut', label: 'Zoom out', icon: ICONS.zoomOut, run: a.zoomOut },
      { id: 'zoom', label: 'Zoom', options: ZOOM_PRESETS, run: a.setZoom, width: 112 },
      { id: 'zoomIn', label: 'Zoom in', icon: ICONS.zoomIn, run: a.zoomIn },
      { id: 'fitWidth', label: 'Fit width', icon: ICONS.fitWidth, run: () => a.setZoom('page-width') },
      { id: 'fitPage', label: 'Fit page', icon: ICONS.fitPage, run: () => a.setZoom('page-fit') },
    ]);
    const zoomSel = tb.get('zoom') as HTMLSelectElement;
    this.customOpt = h('option', { value: 'custom', hidden: true }, '100%');
    zoomSel.append(this.customOpt);
    tb.group([
      { id: 'rotCcw', label: 'Rotate counterclockwise', icon: ICONS.rotCcw, run: () => a.rotate(-1) },
      { id: 'rotCw', label: 'Rotate clockwise', icon: ICONS.rotCw, run: () => a.rotate(1) },
      { id: 'spread', label: 'Two-page view', icon: ICONS.spread, toggle: true, run: a.toggleSpread },
      { id: 'select', label: 'Text selection tool', icon: ICONS.select, toggle: true, run: () => a.setTool('select') },
      { id: 'hand', label: 'Hand tool', icon: ICONS.hand, toggle: true, run: () => a.setTool('hand') },
    ]);

    // Find
    this.searchInput = h('input', {
      type: 'search',
      class: 'snx-pdf-search-input',
      'data-testid': 'pdf-search-input',
      placeholder: t('Find in document'),
      'aria-label': t('Find in document'),
    });
    this.searchCount = h('span', { class: 'snx-pdf-search-count', 'data-testid': 'pdf-search-count', 'aria-live': 'polite' });
    tb.group([
      { id: 'searchPrev', label: 'Previous match', icon: ICONS.up, run: a.searchPrev },
      { id: 'searchNext', label: 'Next match', icon: ICONS.down, run: a.searchNext },
      { id: 'matchCase', label: 'Match case', icon: 'Aa', toggle: true, run: () => this.toggleOpt(this.caseBtn) },
      { id: 'wholeWord', label: 'Whole words', icon: '<u>ab</u>', toggle: true, run: () => this.toggleOpt(this.wordBtn) },
    ]);
    this.caseBtn = tb.get('matchCase') as HTMLButtonElement;
    this.wordBtn = tb.get('wholeWord') as HTMLButtonElement;
    tb.get('searchPrev')!.before(this.searchInput, this.searchCount);
    this.searchInput.addEventListener('input', () => {
      clearTimeout(this.searchTimer);
      this.searchTimer = window.setTimeout(() => this.runSearch(false), 180);
    });
    this.searchInput.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') {
        e.preventDefault();
        clearTimeout(this.searchTimer);
        if (this.searchInput.value !== this.lastQuery) this.runSearch(false);
        else if (e.shiftKey) a.searchPrev();
        else a.searchNext();
      }
    });

    tb.group([
      { id: 'print', label: 'Print', icon: ICONS.print, run: a.print },
      { id: 'download', label: 'Download', icon: ICONS.download, run: a.download },
      { id: 'properties', label: 'Document properties', icon: ICONS.info, run: a.properties },
    ]);

    const ids: Record<string, string> = {
      thumbs: 'pdf-thumbs-toggle',
      outline: 'pdf-outline-toggle',
      prev: 'pdf-prev',
      next: 'pdf-next',
      zoomOut: 'pdf-zoom-out',
      zoom: 'pdf-zoom',
      zoomIn: 'pdf-zoom-in',
      fitWidth: 'pdf-fit-width',
      fitPage: 'pdf-fit-page',
      rotCcw: 'pdf-rotate-ccw',
      rotCw: 'pdf-rotate-cw',
      spread: 'pdf-spread',
      select: 'pdf-tool-select',
      hand: 'pdf-tool-hand',
      searchPrev: 'pdf-search-prev',
      searchNext: 'pdf-search-next',
      matchCase: 'pdf-search-case',
      wholeWord: 'pdf-search-word',
      print: 'pdf-print',
      download: 'pdf-download',
      properties: 'pdf-properties-btn',
    };
    for (const [id, tid] of Object.entries(ids)) tb.get(id)?.setAttribute('data-testid', tid);
    tb.setActive('select', true);
  }

  private toggleOpt(b: HTMLButtonElement): void {
    const on = !b.classList.contains('active');
    b.classList.toggle('active', on);
    b.setAttribute('aria-pressed', String(on));
    if (this.searchInput.value) this.runSearch(false);
  }

  runSearch(again: boolean): void {
    this.lastQuery = this.searchInput.value;
    this.a.search(this.searchInput.value, { caseSensitive: this.caseBtn.classList.contains('active'), wholeWord: this.wordBtn.classList.contains('active') }, again);
  }

  setPage(page: number, count: number): void {
    if (document.activeElement !== this.pageInput) this.pageInput.value = String(page + 1);
    this.pageCount.textContent = `/ ${count}`;
    this.tb.setDisabled('prev', page <= 0);
    this.tb.setDisabled('next', page >= count - 1);
  }

  setZoom(zoom: number, mode: ZoomMode): void {
    const sel = this.tb.get('zoom') as HTMLSelectElement;
    const pct = Math.round(zoom * 100) + '%';
    if (mode !== 'custom') {
      sel.value = mode;
      return;
    }
    const preset = ZOOM_PRESETS.find((p) => Math.abs(Number(p.value) - zoom) < 1e-6);
    if (preset) sel.value = preset.value;
    else {
      this.customOpt.textContent = pct;
      sel.value = 'custom';
    }
  }

  setSearchCount(text: string): void {
    this.searchCount.textContent = text;
  }

  setTool(tool: 'select' | 'hand'): void {
    this.tb.setActive('select', tool === 'select');
    this.tb.setActive('hand', tool === 'hand');
  }
}
