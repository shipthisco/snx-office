/**
 * Hover cards over the grid: a cell's comment (author + text) and a hyperlink's target with the
 * "Ctrl+click to follow" hint. Pointer moves are coalesced to one hit test per animation frame and the
 * lookup is a Map hit per cell, so hovering a 100k-row sheet costs nothing measurable.
 */
import { h } from '../../core/dom';
import type { Comment, Hyperlink, Sheet } from '../model';
import type { SheetView } from '../view/sheetView';

type T = (s: string) => string;

export class HoverTips {
  readonly el: HTMLDivElement;
  private raf = 0;
  private last: { x: number; y: number } | null = null;
  private shown = -1;
  private index: { sheet: Sheet; comments: Comment[]; links: Hyperlink[]; byCell: Map<number, Comment> } | null = null;
  private disposers: (() => void)[] = [];
  /** Suppress while another UI (cell editor, menus) owns the pointer. */
  suppressed: () => boolean = () => false;

  constructor(private view: SheetView, private t: T) {
    this.el = h('div', { class: 'snx-xlsx-tip', role: 'tooltip', 'data-testid': 'xlsx-hover-tip' });
    this.el.style.display = 'none';
    view.layer.append(this.el);
    const move = (e: PointerEvent): void => {
      this.last = { x: e.clientX, y: e.clientY };
      if (!this.raf) this.raf = requestAnimationFrame(() => this.update());
    };
    const leave = (): void => this.hide();
    view.layer.addEventListener('pointermove', move);
    view.layer.addEventListener('pointerleave', leave);
    const offScroll = view.events.on('scroll', () => this.hide());
    this.disposers.push(() => {
      view.layer.removeEventListener('pointermove', move);
      view.layer.removeEventListener('pointerleave', leave);
      offScroll();
    });
  }

  destroy(): void {
    if (this.raf) cancelAnimationFrame(this.raf);
    for (const d of this.disposers) d();
    this.el.remove();
  }

  hide(): void {
    this.shown = -1;
    this.el.style.display = 'none';
  }

  /** Comment at a cell (index rebuilt only when the comment list changed). */
  commentAt(row: number, col: number): Comment | undefined {
    return this.idx().byCell.get(row * 16384 + col);
  }

  linkAt(row: number, col: number): Hyperlink | undefined {
    for (const l of this.idx().links) if (row >= l.ref.r1 && row <= l.ref.r2 && col >= l.ref.c1 && col <= l.ref.c2) return l;
    return undefined;
  }

  private idx(): NonNullable<HoverTips['index']> {
    const s = this.view.sheet;
    const ix = this.index;
    if (ix && ix.sheet === s && ix.comments === s.comments && ix.links === s.hyperlinks) return ix;
    const byCell = new Map<number, Comment>();
    for (const c of s.comments) byCell.set(c.row * 16384 + c.col, c);
    this.index = { sheet: s, comments: s.comments, links: s.hyperlinks, byCell };
    return this.index;
  }

  private update(): void {
    this.raf = 0;
    const p = this.last;
    const s = this.view.sheet;
    if (!p || !s || this.suppressed() || (!s.comments.length && !s.hyperlinks.length)) return this.hide();
    const hit = this.view.hitTest(p.x, p.y);
    if (hit.area !== 'cell') return this.hide();
    const m = this.view.nav.mergeAt(hit.row, hit.col);
    const row = m ? m.r1 : hit.row;
    const col = m ? m.c1 : hit.col;
    const key = row * 16384 + col;
    if (key === this.shown) return;
    const c = this.commentAt(row, col);
    const l = c ? undefined : this.linkAt(row, col);
    if (!c && !l) return this.hide();
    this.shown = key;
    this.el.replaceChildren();
    if (c) {
      this.el.className = 'snx-xlsx-tip snx-xlsx-note';
      if (c.author) this.el.append(h('div', { class: 'snx-xlsx-note-author' }, c.author));
      this.el.append(h('div', { class: 'snx-xlsx-note-text' }, c.text));
    } else if (l) {
      this.el.className = 'snx-xlsx-tip snx-xlsx-linktip';
      this.el.append(
        h('div', { class: 'snx-xlsx-link-target' }, l.tooltip || l.target || (l.location ? '#' + l.location : '')),
        h('div', { class: 'snx-xlsx-link-hint' }, this.t('Ctrl+click to follow the link')),
      );
    }
    const rc = this.view.cellRect(row, m ? m.c2 : col);
    const lw = this.view.layer.clientWidth || 800;
    this.el.style.display = '';
    const w = this.el.offsetWidth || 200;
    let x = rc.x + rc.w + 6;
    if (x + w > lw) x = Math.max(0, rc.x - w - 6);
    this.el.style.left = x + 'px';
    this.el.style.top = Math.max(0, rc.y) + 'px';
  }
}
