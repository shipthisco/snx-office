/** Document outline (bookmarks) panel: a collapsible tree; clicking an entry navigates. Loaded on first show. */
import { h } from '../core/dom';
import type { Viewer } from './viewer';

export interface OutlineNode {
  title: string;
  bold?: boolean;
  italic?: boolean;
  dest: string | unknown[] | null;
  url: string | null;
  count?: number;
  items: OutlineNode[];
}

export class Outline {
  readonly el: HTMLDivElement;
  private loaded = false;

  constructor(private viewer: Viewer, private t: (s: string) => string, private openUrl: (url: string) => void) {
    this.el = h('div', { class: 'snx-pdf-outline', 'data-testid': 'pdf-outline', role: 'tree', 'aria-label': t('Document outline') });
  }

  async load(): Promise<void> {
    if (this.loaded || !this.viewer.doc) return;
    this.loaded = true;
    let nodes: OutlineNode[] = [];
    try {
      nodes = ((await this.viewer.doc.getOutline()) ?? []) as OutlineNode[];
    } catch {
      nodes = [];
    }
    if (!nodes.length) {
      this.el.replaceChildren(h('div', { class: 'snx-pdf-empty' }, this.t('This document has no outline.')));
      return;
    }
    this.el.replaceChildren(this.renderList(nodes, 0));
  }

  private renderList(nodes: OutlineNode[], depth: number): HTMLUListElement {
    const ul = h('ul', { class: 'snx-pdf-outline-list', role: depth ? 'group' : undefined });
    for (const n of nodes) {
      const li = h('li', { class: 'snx-pdf-outline-item', role: 'treeitem' });
      const hasKids = n.items?.length > 0;
      const collapsed = hasKids && (n.count ?? 0) < 0;
      const link = h(
        'button',
        {
          type: 'button',
          class: 'snx-pdf-outline-link',
          'data-testid': 'pdf-outline-item',
          title: n.title,
          onclick: () => {
            if (n.dest != null) void this.viewer.goToDest(n.dest);
            else if (n.url) this.openUrl(n.url);
          },
        },
        n.title || this.t('(untitled)')
      );
      if (n.bold) link.style.fontWeight = '600';
      if (n.italic) link.style.fontStyle = 'italic';
      if (hasKids) {
        const tog = h('button', {
          type: 'button',
          class: 'snx-pdf-outline-toggle',
          'aria-label': this.t('Expand or collapse'),
          'aria-expanded': String(!collapsed),
        });
        tog.textContent = collapsed ? '▸' : '▾';
        let kids: HTMLUListElement | null = null;
        const setOpen = (open: boolean) => {
          tog.textContent = open ? '▾' : '▸';
          tog.setAttribute('aria-expanded', String(open));
          // Children are built only when first expanded (outlines can have thousands of entries).
          if (open && !kids) li.append((kids = this.renderList(n.items, depth + 1)));
          if (kids) kids.hidden = !open;
        };
        tog.addEventListener('click', () => setOpen(tog.getAttribute('aria-expanded') !== 'true'));
        li.append(tog, link);
        if (!collapsed) setOpen(true);
      } else {
        li.append(h('span', { class: 'snx-pdf-outline-spacer' }), link);
      }
      ul.append(li);
    }
    return ul;
  }
}
