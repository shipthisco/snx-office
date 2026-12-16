/**
 * Horizontal ruler above the pages: margins of the caret's column (page text area or table cell), tick marks,
 * the caret paragraph's indents (first line, left, right) and tab stops. The indent markers can be dragged; the
 * new indent is applied on release as one undoable edit. Repositioning is O(1) per frame (no document scans).
 */
import { h } from '../../core/dom';
import type { Indent } from '../model';
import { getParagraph, setParagraphProps } from '../model';
import type { DocxEditor } from './editor';

type Marker = 'first' | 'left' | 'right';

const TW_PER_PX = 15;

interface State {
  page: number;
  /** Column box in page px. */
  boxL: number;
  boxR: number;
  pageW: number;
  pageLeft: number;
  pageRight: number;
  indLeft: number;
  indRight: number;
  firstLine: number;
  /** Tab stop positions from the column edge, twips. */
  tabs: number[];
}

export class Ruler {
  readonly el: HTMLElement;
  private strip: HTMLElement;
  private shadeL: HTMLElement;
  private shadeR: HTMLElement;
  private nums: HTMLElement;
  private tabs: HTMLElement;
  private mk: Record<Marker, HTMLElement>;
  private on = true;
  private st: State | null = null;
  private drag: { m: Marker; x0: number; st: State; guide: HTMLElement; value: number } | null = null;
  private key = '';
  private raf = 0;

  constructor(private ed: DocxEditor) {
    const t = (s: string): string => ed.tr(s);
    this.shadeL = h('div', { class: 'snx-docx-ruler-shade' });
    this.shadeR = h('div', { class: 'snx-docx-ruler-shade' });
    this.nums = h('div', { class: 'snx-docx-ruler-nums' });
    this.tabs = h('div', { class: 'snx-docx-ruler-tabs' });
    const marker = (m: Marker, label: string): HTMLElement => {
      const el = h('div', { class: 'snx-docx-ruler-mk snx-edit-only ' + m, title: t(label), 'aria-label': t(label), 'data-testid': 'docx-ruler-' + m });
      el.addEventListener('mousedown', (e) => this.start(e, m));
      return el;
    };
    this.mk = { first: marker('first', 'First line indent'), left: marker('left', 'Left indent'), right: marker('right', 'Right indent') };
    this.strip = h('div', { class: 'snx-docx-ruler-strip' }, this.shadeL, this.shadeR, this.nums, this.tabs, this.mk.first, this.mk.left, this.mk.right);
    this.el = h('div', { class: 'snx-docx-ruler', 'data-testid': 'docx-ruler', 'aria-hidden': 'true' }, this.strip);
    ed.root.prepend(this.el);
    // The page column moves when the window or the panes beside it resize.
    if (typeof ResizeObserver !== 'undefined') {
      this.ro = new ResizeObserver(() => this.schedule());
      this.ro.observe(ed.root);
    }
  }
  private ro: ResizeObserver | null = null;

  isOn(): boolean {
    return this.on;
  }

  toggle(on = !this.on): void {
    this.on = on;
    this.el.hidden = !on;
    this.key = '';
    if (on) this.update();
    this.ed.tools.update();
  }

  /** Schedule a repaint (selection change, scroll, zoom, layout). */
  schedule(): void {
    if (!this.on || this.raf || typeof requestAnimationFrame !== 'function') return;
    this.raf = requestAnimationFrame(() => {
      this.raf = 0;
      this.update();
    });
  }

  destroy(): void {
    if (this.raf) cancelAnimationFrame(this.raf);
    this.ro?.disconnect();
  }

  private state(): State | null {
    const ed = this.ed;
    const engine = ed.engine;
    const line = ed.caretLine();
    if (!engine || !ed.doc || !line) return null;
    const page = engine.pages[line.page];
    if (!page) return null;
    const pl = line.pl;
    let boxL = pl.boxL;
    let boxR = pl.boxR;
    if (line.part !== 'body') {
      boxL = page.left;
      boxR = page.right;
    }
    const rp = engine.resolver.paragraph(pl.pl.para.props);
    return {
      page: line.page, boxL, boxR, pageW: page.width, pageLeft: page.left, pageRight: page.right,
      indLeft: rp.indLeft, indRight: rp.indRight, firstLine: rp.firstLine,
      tabs: rp.tabs.filter((t) => t.val !== 'clear' && t.val !== 'bar').map((t) => t.pos),
    };
  }

  update(): void {
    const ed = this.ed;
    const view = ed.view;
    if (!this.on || !view) return;
    const st = this.drag?.st ?? this.state();
    this.st = st;
    if (!st) {
      this.strip.hidden = true;
      return;
    }
    this.strip.hidden = false;
    const z = view.getZoom();
    const origin = view.pageToClient(st.page, 0, 0);
    const rect = this.el.getBoundingClientRect();
    const x0 = (origin?.x ?? 0) - rect.left;
    this.strip.style.transform = `translateX(${x0}px)`;
    const key = `${st.pageW}:${z}:${st.boxL}:${st.boxR}`;
    if (key !== this.key) {
      this.key = key;
      this.strip.style.width = st.pageW * z + 'px';
      this.shadeL.style.cssText = `left:0;width:${st.boxL * z}px`;
      this.shadeR.style.cssText = `left:${st.boxR * z}px;width:${Math.max(0, (st.pageW - st.boxR) * z)}px`;
      this.drawTicks(st, z);
    }
    const ind = this.drag ? this.dragIndents() : st;
    const px = (tw: number): number => (st.boxL + tw / TW_PER_PX) * z;
    this.mk.first.style.left = px(ind.indLeft + ind.firstLine) + 'px';
    this.mk.left.style.left = px(ind.indLeft) + 'px';
    this.mk.right.style.left = (st.boxR - ind.indRight / TW_PER_PX) * z + 'px';
    const tk = st.tabs.join(',');
    if (this.tabs.dataset['k'] !== tk + ':' + key) {
      this.tabs.dataset['k'] = tk + ':' + key;
      this.tabs.replaceChildren(...st.tabs.map((tw) => {
        const el = h('span', { class: 'snx-docx-ruler-tab' });
        el.style.left = px(tw) + 'px';
        return el;
      }));
    }
  }

  private drawTicks(st: State, z: number): void {
    const metric = !/^en-(US|CA)/i.test(typeof navigator !== 'undefined' ? navigator.language : 'en-US');
    const unitPx = metric ? 96 / 2.54 : 96;
    const step = metric ? unitPx / 2 : unitPx / 8;
    // Ticks run from the column's left edge (0) in both directions, like Word.
    this.nums.style.backgroundImage = `repeating-linear-gradient(90deg, var(--snx-muted) 0 1px, transparent 1px ${step * z}px)`;
    this.nums.style.backgroundPosition = `${(st.boxL % step) * z}px 0`;
    const d = this.el.ownerDocument;
    const frag = d.createDocumentFragment();
    for (let n = -Math.floor(st.boxL / unitPx); n * unitPx < st.pageW - st.boxL; n++) {
      if (n === 0) continue;
      const s = d.createElement('span');
      s.textContent = String(Math.abs(n));
      s.style.left = (st.boxL + n * unitPx) * z + 'px';
      frag.append(s);
    }
    this.nums.replaceChildren(frag);
  }

  // ------------------------------------------------------------------ dragging

  private snapTw(): number {
    return /^en-(US|CA)/i.test(typeof navigator !== 'undefined' ? navigator.language : 'en-US') ? 90 : 142;
  }

  private start(e: MouseEvent, m: Marker): void {
    const ed = this.ed;
    if (!ed.isEditable() || !this.st || e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const st = this.st;
    const view = ed.view!;
    const box = view.pageBox(st.page);
    const guide = h('div', { class: 'snx-docx-colguide' });
    if (box) guide.style.cssText = `top:${box.top}px;height:${box.h}px;left:0`;
    view.layer.append(guide);
    const value = m === 'first' ? st.indLeft + st.firstLine : m === 'left' ? st.indLeft : st.indRight;
    this.drag = { m, x0: e.clientX, st, guide, value };
    const d = this.el.ownerDocument;
    d.addEventListener('mousemove', this.onMove);
    d.addEventListener('mouseup', this.onUp);
    this.onMove(e);
  }

  private dragIndents(): { indLeft: number; indRight: number; firstLine: number } {
    const dr = this.drag!;
    const st = dr.st;
    if (dr.m === 'first') return { indLeft: st.indLeft, indRight: st.indRight, firstLine: dr.value - st.indLeft };
    if (dr.m === 'left') return { indLeft: dr.value, indRight: st.indRight, firstLine: st.firstLine };
    return { indLeft: st.indLeft, indRight: dr.value, firstLine: st.firstLine };
  }

  private onMove = (e: MouseEvent): void => {
    const dr = this.drag;
    const view = this.ed.view;
    if (!dr || !view) return;
    const st = dr.st;
    const z = view.getZoom();
    const dxTw = ((e.clientX - dr.x0) / z) * TW_PER_PX;
    const start = dr.m === 'first' ? st.indLeft + st.firstLine : dr.m === 'left' ? st.indLeft : st.indRight;
    const snap = this.snapTw();
    const width = (st.boxR - st.boxL) * TW_PER_PX;
    let v = Math.round((start + (dr.m === 'right' ? -dxTw : dxTw)) / snap) * snap;
    // Keep at least ~0.5" of text width and stay within the page.
    const minLeft = -st.boxL * TW_PER_PX;
    if (dr.m === 'right') v = Math.max(-(st.pageW - st.boxR) * TW_PER_PX, Math.min(width - st.indLeft - 720, v));
    else v = Math.max(minLeft, Math.min(width - st.indRight - 720, v));
    dr.value = v;
    const box = view.pageBox(st.page);
    const x = dr.m === 'right' ? st.boxR - v / TW_PER_PX : st.boxL + v / TW_PER_PX;
    if (box) dr.guide.style.left = box.left + x + 'px';
    this.update();
  };

  private onUp = (): void => {
    const dr = this.drag;
    const d = this.el.ownerDocument;
    d.removeEventListener('mousemove', this.onMove);
    d.removeEventListener('mouseup', this.onUp);
    if (!dr) return;
    dr.guide.remove();
    const next = this.dragIndents();
    this.drag = null;
    const st = dr.st;
    if (next.indLeft !== st.indLeft || next.indRight !== st.indRight || next.firstLine !== st.firstLine) this.apply(next);
    else this.update();
  };

  private apply(v: { indLeft: number; indRight: number; firstLine: number }): void {
    const ed = this.ed;
    const doc = ed.doc;
    const paras = ed.selectedParagraphs();
    if (!doc || !paras.length) return;
    const base = getParagraph(doc, paras[0].id).props.ind;
    const ind: Indent = { left: v.indLeft };
    if (v.indRight || base?.right != null) ind.right = v.indRight;
    if (v.firstLine < 0) ind.hanging = -v.firstLine;
    else if (v.firstLine > 0 || base?.firstLine != null) ind.firstLine = v.firstLine;
    ed.apply(setParagraphProps(doc, paras.map((p) => p.id), { ind }), { select: ed.sel ?? undefined, label: 'Indent' });
    ed.focus();
  }
}
