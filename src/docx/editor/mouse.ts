/**
 * Mouse: click to place the caret, drag to select (by character, word or paragraph after a double / triple click),
 * shift-click to extend, autoscroll while dragging outside the viewport, image selection on click, header/footer
 * entry on double click, and the context menu. Table border dragging is delegated to TableUi.
 */
import type { Pos } from '../model';
import { comparePos, getParagraph, paragraphText } from '../model';
import { hitTest, partOf } from '../layout';
import * as A from './actions';
import type { DocxEditor } from './editor';
import { isCollapsed } from './commands';

type Unit = 'char' | 'word' | 'para';

interface Drag {
  unit: Unit;
  /** The anchor range (a word / paragraph for unit drags). */
  a0: Pos;
  a1: Pos;
  part: string;
  x: number;
  y: number;
  raf: number;
}

export class MouseController {
  private scroll: HTMLElement | null = null;
  private drag: Drag | null = null;

  constructor(private ed: DocxEditor) {}

  attach(scroll: HTMLElement): void {
    this.detach();
    this.scroll = scroll;
    scroll.addEventListener('mousedown', this.onDown);
    scroll.addEventListener('mousemove', this.onHover);
    scroll.addEventListener('contextmenu', this.onContext);
  }

  detach(): void {
    const s = this.scroll;
    if (s) {
      s.removeEventListener('mousedown', this.onDown);
      s.removeEventListener('mousemove', this.onHover);
      s.removeEventListener('contextmenu', this.onContext);
    }
    this.endDrag();
    this.scroll = null;
  }

  /** Model hit at a client point, limited to `part` ('body' or a header/footer path); null outside pages. */
  hitAt(clientX: number, clientY: number, part: string | null): { pos: Pos; page: number; part: string } | null {
    const ed = this.ed;
    const view = ed.view;
    const engine = ed.engine;
    if (!view || !engine) return null;
    const p = view.clientToPage(clientX, clientY);
    if (!p) return null;
    const h = hitTest(engine, p.page, p.x, p.y);
    if (!h) return null;
    const hp = h.part === 'body' ? 'body' : (h.partPath ?? 'body');
    if (part == null || hp === part) return { pos: h.pos, page: p.page, part: hp };
    const pos = ed.hitPage(p.page, p.x, p.y, part);
    return pos ? { pos, page: p.page, part } : null;
  }

  private currentPart(): string {
    const ed = this.ed;
    return ed.sel && ed.doc ? partOf(ed.doc, ed.sel.focus.para) : 'body';
  }

  /** Double click in the top/bottom margin of a page without a header/footer creates one (Word). */
  private createPartAt(e: MouseEvent): boolean {
    const ed = this.ed;
    const pt = ed.view?.clientToPage(e.clientX, e.clientY);
    const p = pt ? ed.engine?.pages[pt.page] : undefined;
    if (!pt || !p) return false;
    const kind = pt.y < p.top && !p.header ? 'header' : pt.y > p.bottom && !p.footer ? 'footer' : null;
    if (!kind) return false;
    ed.selPage = pt.page;
    ed.tools.editHeaderFooter(kind);
    return true;
  }

  private onDown = (e: MouseEvent): void => {
    const ed = this.ed;
    if (!ed.doc || e.button !== 0) return;
    const target = e.target as HTMLElement | null;
    if (!target?.closest?.('.snx-docx-page')) {
      // Background around the pages: keep the selection, take keyboard focus.
      setTimeout(() => ed.focus(), 0);
      return;
    }
    if (ed.tables.startResize(e)) return;
    ed.tables.closeMenu();
    const cur = this.currentPart();
    // Header/footer are entered by double click (Word); a single click stays in the current part, or leaves it.
    const enterPart = e.detail >= 2 && ed.isEditable();
    if (enterPart && e.detail === 2 && this.createPartAt(e)) {
      e.preventDefault();
      return;
    }
    let hit = this.hitAt(e.clientX, e.clientY, enterPart ? null : cur === 'body' ? 'body' : null);
    if (hit && !enterPart && cur !== 'body' && hit.part !== cur) hit = this.hitAt(e.clientX, e.clientY, 'body');
    if (!hit) return;
    e.preventDefault();
    ed.focus();
    A.breakMerge(ed);
    // Entering a header/footer (or leaving it) by double click places the caret; it does not select a word.
    const unit: Unit = hit.part !== cur ? 'char' : e.detail === 2 ? 'word' : e.detail >= 3 ? 'para' : 'char';
    let a0 = hit.pos;
    let a1 = hit.pos;
    if (unit === 'word') [a0, a1] = ed.wordRange(hit.pos);
    else if (unit === 'para') [a0, a1] = ed.paragraphRange(hit.pos);
    else if (target.classList.contains('snx-docx-img')) {
      const r = this.imageAt(hit.pos);
      if (r) [a0, a1] = r;
    }
    if (e.shiftKey && ed.sel && unit === 'char' && partOf(ed.doc, ed.sel.anchor.para) === hit.part) {
      ed.setSelection(ed.sel.anchor, hit.pos, { page: hit.page });
      a0 = a1 = ed.sel.anchor;
    } else ed.setSelection(a0, a1, { page: hit.page });
    this.drag = { unit, a0, a1, part: hit.part, x: e.clientX, y: e.clientY, raf: 0 };
    const d = ed.host.ownerDocument;
    d.addEventListener('mousemove', this.onMove);
    d.addEventListener('mouseup', this.onUp);
  };

  /** The image object at/next to a hit position: [offset, offset+1]. */
  private imageAt(pos: Pos): [Pos, Pos] | null {
    const text = paragraphText(getParagraph(this.ed.doc!, pos.para));
    const o = text[pos.offset] === '￼' ? pos.offset : text[pos.offset - 1] === '￼' ? pos.offset - 1 : -1;
    return o < 0 ? null : [{ para: pos.para, offset: o }, { para: pos.para, offset: o + 1 }];
  }

  private onMove = (e: MouseEvent): void => {
    const dr = this.drag;
    if (!dr) return;
    dr.x = e.clientX;
    dr.y = e.clientY;
    this.extend();
    this.autoscroll();
  };

  private extend(): void {
    const dr = this.drag;
    const ed = this.ed;
    if (!dr || !ed.doc) return;
    const hit = this.hitAt(dr.x, dr.y, dr.part);
    if (!hit) return;
    let f0 = hit.pos;
    let f1 = hit.pos;
    if (dr.unit === 'word') [f0, f1] = ed.wordRange(hit.pos);
    else if (dr.unit === 'para') [f0, f1] = ed.paragraphRange(hit.pos);
    const before = comparePos(ed.doc, f0, dr.a0) < 0;
    const anchor = before ? dr.a1 : dr.a0;
    const focus = before ? f0 : f1;
    const s = ed.sel;
    if (s && s.anchor.para === anchor.para && s.anchor.offset === anchor.offset && s.focus.para === focus.para && s.focus.offset === focus.offset) return;
    ed.setSelection(anchor, focus, { page: hit.page });
  }

  /** While the pointer is above/below the viewport, scroll proportionally and keep extending. */
  private autoscroll(): void {
    const dr = this.drag;
    const s = this.scroll;
    if (!dr || !s || dr.raf) return;
    const tick = (): void => {
      dr.raf = 0;
      if (this.drag !== dr) return;
      const r = s.getBoundingClientRect();
      let dy = 0;
      if (dr.y < r.top) dy = dr.y - r.top;
      else if (dr.y > r.bottom) dy = dr.y - r.bottom;
      if (!dy) return;
      s.scrollTop += Math.max(-60, Math.min(60, dy / 2));
      this.ed.view?.renderVisible();
      this.extend();
      dr.raf = requestAnimationFrame(tick);
    };
    dr.raf = requestAnimationFrame(tick);
  }

  private onUp = (): void => {
    const ed = this.ed;
    this.endDrag();
    if (ed.painter) A.applyPainter(ed);
  };

  private endDrag(): void {
    const dr = this.drag;
    if (dr?.raf) cancelAnimationFrame(dr.raf);
    this.drag = null;
    const d = this.ed.host.ownerDocument;
    d.removeEventListener('mousemove', this.onMove);
    d.removeEventListener('mouseup', this.onUp);
  }

  private onHover = (e: MouseEvent): void => {
    if (this.drag || e.buttons) return;
    this.ed.tables.hover(e);
  };

  private onContext = (e: MouseEvent): void => {
    const ed = this.ed;
    if (!ed.doc) return;
    const target = e.target as HTMLElement | null;
    if (!target?.closest?.('.snx-docx-page')) return;
    e.preventDefault();
    const hit = this.hitAt(e.clientX, e.clientY, this.currentPart());
    if (hit && ed.sel) {
      const r = ed.range()!;
      const inside = !isCollapsed(ed.sel) && comparePos(ed.doc, r[0], hit.pos) <= 0 && comparePos(ed.doc, hit.pos, r[1]) <= 0;
      if (!inside) ed.setSelection(hit.pos, hit.pos, { page: hit.page });
    }
    ed.focus();
    ed.tables.openMenu(e.clientX, e.clientY);
  };
}
