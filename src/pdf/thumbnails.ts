/**
 * Thumbnail rail. Placeholders for every page (sized from the page aspect), rendered lazily when they
 * scroll into the rail, one at a time and only while the main view is idle. A thumbnail is drawn from
 * the main page canvas when one exists (no extra rasterisation), otherwise rendered small. Results are
 * stored as compressed JPEG blobs keyed by page identity, so reordering pages re-uses them.
 * Pages can be multi-selected (Ctrl/Shift+click, Shift+arrows) for page operations and reordered by
 * dragging or from the keyboard (Alt+Up/Down moves the selection one place, Alt+Home/End to the ends).
 */
import { h } from '../core/dom';
import { displaySize, normRotation } from './geometry';
import type { Viewer } from './viewer';

const THUMB_W = 116;

export interface ThumbHooks {
  /** Drag-and-drop reorder: move the pages at `from` before index `to`. */
  onMove?(from: number[], to: number): void;
  onSelect?(indices: number[]): void;
}

export class Thumbnails {
  readonly el: HTMLDivElement;
  private items: HTMLButtonElement[] = [];
  private cache = new Map<number, { url: string; rot: number }>();
  private visible = new Set<number>();
  private io: IntersectionObserver | null = null;
  private busy = false;
  private shown = false;
  private destroyed = false;
  private timer = 0;
  private offs: (() => void)[] = [];
  private selected = new Set<number>();
  private anchor = -1;
  private editable = true;
  private dragFrom: number[] | null = null;
  /** Page index to focus after the next rebuild (keyboard reorder). */
  private focusAfterBuild = -1;

  constructor(private viewer: Viewer, private t: (s: string) => string, private hooks: ThumbHooks = {}) {
    this.el = h('div', { class: 'snx-pdf-thumbs', 'data-testid': 'pdf-thumbs', role: 'listbox', 'aria-label': t('Page thumbnails'), 'aria-multiselectable': 'true' });
    this.offs.push(viewer.events.on('pagechange', ({ page }) => this.setCurrent(page)));
    this.offs.push(viewer.events.on('layoutchange', () => this.resize()));
    this.offs.push(viewer.events.on('pageschange', () => this.build()));
    this.el.addEventListener('dragover', this.onDragOver);
    this.el.addEventListener('drop', this.onDrop);
    this.el.addEventListener('dragleave', () => this.clearDropMark());
    this.el.addEventListener('keydown', this.onKey);
  }

  setEditable(on: boolean): void {
    this.editable = on;
    for (const it of this.items) it.draggable = on;
  }

  /** Build placeholders. Cheap: no rendering until shown. */
  build(): void {
    const n = this.viewer.pageCount;
    const keys = new Set(this.viewer.entries.map((e) => e.key));
    for (const [k, v] of this.cache)
      if (!keys.has(k)) {
        URL.revokeObjectURL(v.url);
        this.cache.delete(k);
      }
    this.selected = new Set([...this.selected].filter((k) => keys.has(k)));
    this.io?.disconnect();
    this.visible.clear();
    this.items = [];
    const frag = document.createDocumentFragment();
    for (let i = 0; i < n; i++) {
      const key = this.viewer.entries[i].key;
      const img = h('div', { class: 'snx-pdf-thumb-img' });
      const c = this.cache.get(key);
      if (c) img.append(h('img', { src: c.url, alt: '', draggable: 'false' }));
      const b = h(
        'button',
        {
          type: 'button',
          class: 'snx-pdf-thumb' + (this.selected.has(key) ? ' selected' : ''),
          'data-testid': `pdf-thumb-${i + 1}`,
          'data-page': String(i),
          role: 'option',
          'aria-label': this.t('Page') + ' ' + (i + 1),
          'aria-keyshortcuts': 'Alt+ArrowUp Alt+ArrowDown',
          tabindex: i === Math.min(this.viewer.current, n - 1) ? '0' : '-1',
          draggable: this.editable,
        },
        img,
        h('span', { class: 'snx-pdf-thumb-label' }, String(i + 1))
      );
      b.addEventListener('click', (e) => this.onClick(i, e));
      b.addEventListener('dragstart', (e) => this.onDragStart(i, e));
      b.addEventListener('dragend', () => {
        this.dragFrom = null;
        this.clearDropMark();
      });
      this.items.push(b);
      frag.append(b);
    }
    this.el.replaceChildren(frag);
    this.io = null;
    this.resize();
    if (this.shown) this.setShown(true);
    this.setCurrent(this.viewer.current);
    if (this.focusAfterBuild >= 0) {
      this.items[Math.min(this.focusAfterBuild, n - 1)]?.focus();
      this.focusAfterBuild = -1;
    }
  }

  /** Arrow keys move between thumbnails (Shift extends the selection); Alt+arrows reorder pages. */
  private onKey = (e: KeyboardEvent): void => {
    const it = (e.target as Element).closest?.('.snx-pdf-thumb') as HTMLElement | null;
    if (!it || e.ctrlKey || e.metaKey) return;
    const i = Number(it.dataset['page']);
    const n = this.items.length;
    const up = e.key === 'ArrowUp' || e.key === 'ArrowLeft';
    const down = e.key === 'ArrowDown' || e.key === 'ArrowRight';
    const nav = up || down || e.key === 'Home' || e.key === 'End';
    if (!nav) return;
    e.preventDefault();
    e.stopPropagation();
    const key = this.viewer.entries[i]?.key;
    if (e.altKey) {
      if (!this.editable || key == null) return;
      if (!this.selected.has(key)) {
        this.selected = new Set([key]);
        this.anchor = i;
      }
      const from = this.selectedIndices();
      const lo = from[0];
      const hi = from[from.length - 1];
      let to: number;
      if (e.key === 'Home') to = 0;
      else if (e.key === 'End') to = n;
      else if (up) to = Math.max(0, lo - 1);
      else to = Math.min(n, hi + 2);
      // Focus follows the moved block: its first page lands at `to` (minus the pages moved from before it).
      const dest = to - from.filter((x) => x < to).length;
      if (dest === lo) return;
      this.focusAfterBuild = dest;
      this.hooks.onMove?.(from, to);
      return;
    }
    const j = e.key === 'Home' ? 0 : e.key === 'End' ? n - 1 : Math.max(0, Math.min(n - 1, i + (up ? -1 : 1)));
    if (j === i && !e.shiftKey) return;
    const target = this.items[j];
    if (e.shiftKey) {
      if (this.anchor < 0) this.anchor = i;
      const [a, b] = [Math.min(this.anchor, j), Math.max(this.anchor, j)];
      this.selected = new Set(this.viewer.entries.slice(a, b + 1).map((x) => x.key));
    } else {
      this.selected = new Set([this.viewer.entries[j].key]);
      this.anchor = j;
      this.viewer.goToPage(j);
    }
    this.paintSelection();
    for (const x of this.items) x.tabIndex = -1;
    target.tabIndex = 0;
    target.focus();
  };

  private onClick(i: number, e: MouseEvent): void {
    const key = this.viewer.entries[i]?.key;
    if (key == null) return;
    if (e.shiftKey && this.anchor >= 0) {
      const [a, b] = [Math.min(this.anchor, i), Math.max(this.anchor, i)];
      this.selected = new Set(this.viewer.entries.slice(a, b + 1).map((x) => x.key));
    } else if (e.ctrlKey || e.metaKey) {
      if (this.selected.has(key)) this.selected.delete(key);
      else this.selected.add(key);
      this.anchor = i;
    } else {
      this.selected = new Set([key]);
      this.anchor = i;
      this.viewer.goToPage(i);
    }
    this.paintSelection();
  }

  private paintSelection(): void {
    this.items.forEach((it, i) => {
      const on = this.selected.has(this.viewer.entries[i]?.key);
      it.classList.toggle('selected', on);
      it.setAttribute('aria-selected', String(on));
    });
    this.hooks.onSelect?.(this.selectedIndices());
  }

  /** Selected page indices, ascending. */
  selectedIndices(): number[] {
    const out: number[] = [];
    this.viewer.entries.forEach((e, i) => {
      if (this.selected.has(e.key)) out.push(i);
    });
    return out;
  }

  clearSelection(): void {
    this.selected.clear();
    this.paintSelection();
  }

  private onDragStart(i: number, e: DragEvent): void {
    if (!this.editable) return e.preventDefault();
    const key = this.viewer.entries[i].key;
    if (!this.selected.has(key)) {
      this.selected = new Set([key]);
      this.paintSelection();
    }
    this.dragFrom = this.selectedIndices();
    e.dataTransfer?.setData('text/plain', 'snx-pages');
    if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move';
  }

  private dropIndex(e: DragEvent): number {
    const it = (e.target as Element).closest?.('.snx-pdf-thumb') as HTMLElement | null;
    if (!it) return this.items.length;
    const i = Number(it.dataset['page']);
    const r = it.getBoundingClientRect();
    return e.clientY > r.top + r.height / 2 ? i + 1 : i;
  }

  private onDragOver = (e: DragEvent): void => {
    if (!this.dragFrom) return;
    e.preventDefault();
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'move';
    const to = this.dropIndex(e);
    this.clearDropMark();
    const it = this.items[Math.min(to, this.items.length - 1)];
    it?.classList.add(to >= this.items.length ? 'drop-after' : 'drop-before');
  };

  private onDrop = (e: DragEvent): void => {
    if (!this.dragFrom) return;
    e.preventDefault();
    const to = this.dropIndex(e);
    const from = this.dragFrom;
    this.dragFrom = null;
    this.clearDropMark();
    this.hooks.onMove?.(from, to);
  };

  private clearDropMark(): void {
    for (const el of this.el.querySelectorAll('.drop-before, .drop-after')) el.classList.remove('drop-before', 'drop-after');
  }

  private resize(): void {
    const sizes = this.viewer.sizes;
    for (let i = 0; i < this.items.length; i++) {
      if (!sizes[i]) continue;
      const d = displaySize(sizes[i], 1, this.viewer.rotation);
      const box = this.items[i].firstElementChild as HTMLElement;
      box.style.width = THUMB_W + 'px';
      box.style.height = Math.round((THUMB_W * d.h) / d.w) + 'px';
    }
    if (this.shown) this.pump();
  }

  setShown(on: boolean): void {
    this.shown = on;
    if (on && !this.io && typeof IntersectionObserver !== 'undefined') {
      this.io = new IntersectionObserver(
        (entries) => {
          for (const e of entries) {
            const i = Number((e.target as HTMLElement).dataset['page']);
            if (e.isIntersecting) this.visible.add(i);
            else this.visible.delete(i);
          }
          this.pump();
        },
        { root: this.el, rootMargin: '300px 0px' }
      );
      for (const it of this.items) this.io.observe(it);
    }
    if (on) {
      this.setCurrent(this.viewer.current);
      this.pump();
    }
  }

  private setCurrent(page: number): void {
    for (const el of this.el.querySelectorAll('.snx-pdf-thumb.current')) el.classList.remove('current');
    const it = this.items[page];
    if (!it) return;
    it.classList.add('current');
    // Roving tab stop: Tab enters the rail at the current page (unless focus is already inside).
    if (!this.el.contains(document.activeElement)) {
      for (const el of this.el.querySelectorAll('.snx-pdf-thumb[tabindex="0"]')) (el as HTMLElement).tabIndex = -1;
      it.tabIndex = 0;
    }
    if (this.shown) {
      const r = it.getBoundingClientRect();
      const pr = this.el.getBoundingClientRect();
      if (r.top < pr.top || r.bottom > pr.bottom) it.scrollIntoView({ block: 'nearest' });
    }
  }

  private totalRot(i: number): number {
    return normRotation((this.viewer.entries[i]?.rotate ?? 0) + this.viewer.rotation);
  }

  /** Render the next needed visible thumbnail, if the main view is idle. */
  private pump(): void {
    if (!this.shown || this.busy || this.destroyed) return;
    const next = [...this.visible]
      .sort((a, b) => a - b)
      .find((i) => {
        const e = this.viewer.entries[i];
        return e && this.cache.get(e.key)?.rot !== this.totalRot(i);
      });
    if (next == null) return;
    if (!this.viewer.isIdle()) {
      clearTimeout(this.timer);
      this.timer = window.setTimeout(() => this.pump(), 120);
      return;
    }
    this.busy = true;
    void this.renderThumb(next)
      .catch(() => undefined)
      .finally(() => {
        this.busy = false;
        if (!this.destroyed) setTimeout(() => this.pump(), 0);
      });
  }

  private async renderThumb(i: number): Promise<void> {
    const entry = this.viewer.entries[i];
    const rot = this.totalRot(i);
    const page = await this.viewer.getEntryPage(entry);
    const dpr = Math.min(2, window.devicePixelRatio || 1);
    const total = normRotation(page.rotate + rot);
    const vp1 = page.getViewport({ scale: 1, rotation: total });
    const scale = (THUMB_W * dpr) / vp1.width;
    const c = document.createElement('canvas');
    c.width = Math.max(1, Math.round(vp1.width * scale));
    c.height = Math.max(1, Math.round(vp1.height * scale));
    const view = this.viewer.view(i);
    const src = view?.key === entry.key ? view.currentCanvas() : null;
    if (src && src.width >= c.width && this.totalRot(i) === rot) {
      const ctx = c.getContext('2d')!;
      ctx.imageSmoothingQuality = 'high';
      ctx.drawImage(src, 0, 0, c.width, c.height);
    } else {
      const vp = page.getViewport({ scale, rotation: total });
      await page.render({ canvas: c, viewport: vp }).promise;
    }
    const blob = await new Promise<Blob | null>((r) => c.toBlob(r, 'image/jpeg', 0.85));
    c.width = c.height = 0;
    if (!blob || this.destroyed) return;
    const url = URL.createObjectURL(blob);
    const old = this.cache.get(entry.key);
    if (old) URL.revokeObjectURL(old.url);
    this.cache.set(entry.key, { url, rot });
    const idx = this.viewer.entries.indexOf(entry);
    const box = this.items[idx]?.firstElementChild as HTMLElement | undefined;
    if (box) box.replaceChildren(h('img', { src: url, alt: '', draggable: 'false' }));
  }

  destroy(): void {
    this.destroyed = true;
    clearTimeout(this.timer);
    this.io?.disconnect();
    this.offs.forEach((f) => f());
    this.el.removeEventListener('keydown', this.onKey);
    for (const v of this.cache.values()) URL.revokeObjectURL(v.url);
    this.el.remove();
  }
}
