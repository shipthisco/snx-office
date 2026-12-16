/**
 * Annotations sidebar: every annotation (ours and the file's) with kind, page, author, date and
 * text; click to jump and select, delete from the list. Rebuilt at most once per frame and only
 * while visible. Originals on pages not yet visited are imported in the background, in idle time.
 */
import { h, rafThrottle } from '../../core/dom';
import { formatDate } from './editors';
import { importPageAnnots } from './import';
import { pageAnnotations } from './data';
import type { AnnotLayer } from './layer';
import type { Annot, AnnotKind } from './model';

const LABELS: Record<AnnotKind, string> = {
  highlight: 'Highlight',
  underline: 'Underline',
  strikeout: 'Strikethrough',
  ink: 'Drawing',
  freetext: 'Text box',
  note: 'Note',
  rect: 'Rectangle',
  ellipse: 'Ellipse',
  line: 'Line',
  arrow: 'Arrow',
  stamp: 'Stamp',
};

export class AnnotPanel {
  readonly el: HTMLDivElement;
  private list: HTMLDivElement;
  private shown = false;
  private scanning = false;
  private readOnly = false;
  private schedule: () => void;
  private offs: (() => void)[] = [];

  constructor(private layer: AnnotLayer, private t: (s: string) => string) {
    this.list = h('div', { class: 'snx-pdf-annot-list', role: 'list' });
    this.el = h('div', { class: 'snx-pdf-annot-panel', 'data-testid': 'pdf-annot-panel', hidden: true }, h('div', { class: 'snx-pdf-panel-title' }, t('Comments')), this.list);
    this.schedule = rafThrottle(() => this.render());
    this.offs.push(
      layer.store.events.on('change', () => this.shown && this.schedule()),
      layer.events.on('select', () => this.shown && this.schedule()),
      layer.viewer.events.on('pageschange', () => this.shown && this.schedule())
    );
  }

  setReadOnly(on: boolean): void {
    this.readOnly = on;
    if (this.shown) this.schedule();
  }

  setShown(on: boolean): void {
    this.shown = on;
    this.el.hidden = !on;
    if (on) {
      this.render();
      void this.scanAll();
    }
  }

  /** Import the file's annotations from every page, one page per idle slot. */
  private async scanAll(): Promise<void> {
    if (this.scanning) return;
    this.scanning = true;
    const v = this.layer.viewer;
    for (let i = 0; i < v.entries.length && this.shown; i++) {
      const e = v.entries[i];
      if (!e || e.src !== 0 || this.layer.store.isImported(e.key)) continue;
      await new Promise<void>((r) => (typeof requestIdleCallback === 'function' ? requestIdleCallback(() => r(), { timeout: 200 }) : setTimeout(r, 16)));
      try {
        const page = await v.getEntryPage(e);
        this.layer.store.importPage(e.key, importPageAnnots(await pageAnnotations(page), e.key));
      } catch {
        /* unreadable page: skip */
      }
    }
    this.scanning = false;
  }

  private render(): void {
    if (!this.shown) return;
    const v = this.layer.viewer;
    const order = new Map(v.entries.map((e, i) => [e.key, i]));
    const all = this.layer.store
      .all()
      .filter((a) => order.has(a.page))
      .sort((a, b) => order.get(a.page)! - order.get(b.page)! || b.rect[3] - a.rect[3] || a.rect[0] - b.rect[0]);
    if (!all.length) {
      this.list.replaceChildren(h('div', { class: 'snx-pdf-empty' }, this.t('No comments or markup yet.')));
      return;
    }
    const frag = document.createDocumentFragment();
    for (const a of all) frag.append(this.item(a, order.get(a.page)!));
    this.list.replaceChildren(frag);
  }

  private item(a: Annot, pageIndex: number): HTMLElement {
    const t = this.t;
    const sel = this.layer.selected === a.id;
    const del = this.readOnly
      ? null
      : h(
          'button',
          {
            type: 'button',
            class: 'snx-pdf-annot-del',
            'data-testid': 'pdf-annot-delete',
            title: t('Delete'),
            'aria-label': t('Delete'),
            onclick: (e: Event) => {
              e.stopPropagation();
              this.layer.store.remove(a.id);
            },
          },
          '×'
        );
    const text = a.kind === 'stamp' ? (a.label ?? a.contents) : a.contents;
    const el = h(
      'div',
      {
        class: 'snx-pdf-annot-item' + (sel ? ' selected' : ''),
        role: 'listitem',
        tabindex: '0',
        'data-testid': 'pdf-annot-item',
        'data-annot-kind': a.kind,
        onclick: () => this.layer.reveal(a.id),
      },
      h(
        'div',
        { class: 'snx-pdf-annot-meta' },
        h('span', { class: 'snx-pdf-annot-swatch', style: `background:${a.color}` }),
        h('strong', {}, t(LABELS[a.kind])),
        h('span', { class: 'snx-pdf-annot-page' }, `${t('Page')} ${pageIndex + 1}`),
        del
      ),
      h('div', { class: 'snx-pdf-annot-by' }, `${a.author || t('Unknown author')} · ${formatDate(a.modified || a.created)}`),
      text ? h('div', { class: 'snx-pdf-annot-text' }, text.length > 160 ? text.slice(0, 160) + '…' : text) : null
    );
    el.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') this.layer.reveal(a.id);
    });
    return el;
  }

  destroy(): void {
    this.offs.forEach((f) => f());
    this.el.remove();
  }
}
