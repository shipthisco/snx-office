/**
 * Pointer and keyboard interaction for annotation tools: create (ink, shapes, lines, free text,
 * notes, stamps, signatures, text markup from the selection) and edit (select, move, resize,
 * recolour, delete). One delegated listener on the scroll content; during a drag only the dragged
 * element is touched, once per animation frame, and the store is updated once on release.
 */
import { clientRectToPdf, clientToPdf, type PageFrame } from './coords';
import { openNotePopup, openTextEditor, placementOf, type OpenEditor } from './editors';
import type { AnnotLayer, Overlay } from './layer';
import {
  canResize,
  defaultsFor,
  mergeLineRects,
  newId,
  normalize,
  resize,
  simplifyPath,
  stampColor,
  translate,
  MARKUP_KINDS,
  NOTE_SIZE,
  type Annot,
  type AnnotKind,
  type Rect,
} from './model';
import { pathD, renderAnnot, renderSelection, resizeRect, svgEl, stampFontSize, type Handle } from './render';
import { drawSignature, placeSignature, type Signature } from './signature';

export type Tool = 'select' | 'hand' | AnnotKind | 'signature';

const DRAW_TOOLS: readonly Tool[] = ['ink', 'rect', 'ellipse', 'line', 'arrow', 'freetext', 'note', 'stamp', 'signature'];
/** Tools drawn by dragging (sketch()); anything else must never reach it. */
const SKETCH_TOOLS: readonly Tool[] = ['ink', 'rect', 'ellipse', 'line', 'arrow'];

export interface ToolHost {
  /** The active tool changed (also when a tool finishes and returns to select). */
  onTool?(tool: Tool): void;
  author(): string;
  t(s: string): string;
  /** Element dialogs are appended to. */
  dialogHost: HTMLElement;
}

export class AnnotTools {
  tool: Tool = 'select';
  /** Per-tool colour and width chosen by the user. */
  private style = new Map<Tool, { color: string; width: number }>();
  stamp = 'APPROVED';
  fontSize = 12;
  signature: Signature | null = null;
  private editor: OpenEditor | null = null;
  private readOnly = false;
  private content: HTMLElement;
  private scroll: HTMLElement;

  constructor(private layer: AnnotLayer, private host: ToolHost) {
    this.content = layer.viewer.contentEl;
    this.scroll = layer.viewer.scrollEl;
    this.content.addEventListener('pointerdown', this.onPointerDown);
    this.content.addEventListener('dblclick', this.onDblClick);
    this.content.addEventListener('pointerup', this.onPointerUp);
    layer.viewer.events.on('zoomchange', () => this.closeEditor());
    // The initial tool needs its class too: the select tool's hit areas depend on it.
    this.applyToolClasses();
  }

  private applyToolClasses(): void {
    const tool = this.tool;
    for (const c of [...this.scroll.classList]) if (c.startsWith('snx-pdf-tool-')) this.scroll.classList.remove(c);
    this.scroll.classList.add('snx-pdf-tool-' + tool);
    this.scroll.classList.toggle('snx-pdf-drawing', DRAW_TOOLS.includes(tool));
    this.scroll.classList.toggle('snx-pdf-marking', MARKUP_KINDS.includes(tool as AnnotKind));
  }

  setReadOnly(on: boolean): void {
    this.readOnly = on;
    if (on) this.setTool('select');
    this.layer.setInteractive(!on);
  }

  setTool(tool: Tool): void {
    this.closeEditor();
    this.tool = tool;
    this.applyToolClasses();
    if (tool !== 'select') this.layer.select(null);
    if (tool === 'signature' && !this.signature) void this.newSignature();
    this.host.onTool?.(tool);
    // Text already selected when a markup tool is picked: mark it up right away.
    if (MARKUP_KINDS.includes(tool as AnnotKind)) this.markupSelection(tool as AnnotKind);
  }

  async newSignature(): Promise<void> {
    const sig = await drawSignature(this.host.dialogHost, this.host.t);
    if (sig) this.signature = sig;
    else if (!this.signature && this.tool === 'signature') this.setTool('select');
  }

  styleFor(tool: Tool): { color: string; width: number } {
    let s = this.style.get(tool);
    if (!s) {
      const d = defaultsFor(tool === 'signature' ? 'ink' : tool === 'select' || tool === 'hand' ? 'ink' : tool);
      s = { color: tool === 'signature' ? '#1e3a8a' : d.color, width: d.width || 2 };
      this.style.set(tool, s);
    }
    return s;
  }

  /** Colour picker: recolours the selection, or sets the colour of the active tool. */
  setColor(color: string): void {
    const a = this.selectedAnnot();
    if (a && !a.locked) this.layer.store.update({ ...a, color });
    else this.styleFor(this.tool).color = color;
  }

  setWidth(width: number): void {
    const a = this.selectedAnnot();
    if (a && !a.locked && (a.kind === 'ink' || a.kind === 'rect' || a.kind === 'ellipse' || a.kind === 'line' || a.kind === 'arrow')) this.layer.store.update({ ...a, width });
    else this.styleFor(this.tool).width = width;
  }

  selectedAnnot(): Annot | undefined {
    return this.layer.selected ? this.layer.store.get(this.layer.selected) : undefined;
  }

  deleteSelected(): boolean {
    const a = this.selectedAnnot();
    if (!a || this.readOnly) return false;
    this.layer.select(null);
    this.layer.store.remove(a.id);
    return true;
  }

  private base(kind: AnnotKind, page: number): Annot {
    const now = new Date().toISOString();
    const d = defaultsFor(kind);
    const st = this.styleFor(this.tool);
    return {
      id: newId(),
      kind,
      page,
      rect: [0, 0, 0, 0],
      color: MARKUP_KINDS.includes(kind) || DRAW_TOOLS.includes(this.tool) ? st.color : d.color,
      opacity: d.opacity,
      width: st.width,
      author: this.host.author(),
      created: now,
      modified: now,
      contents: '',
    };
  }

  // ---------- pointer ----------

  private onPointerDown = (e: PointerEvent): void => {
    if (e.button !== 0 || this.readOnly) return;
    const target = e.target as Element;
    if (target.closest('input, textarea, select, button, a, .snx-pdf-popup, .snx-pdf-form-field')) return;
    if (this.tool === 'hand') return;
    const o = this.layer.overlayAt(target);
    // We prevent default below (no text selection while drawing), which also stops the focus move:
    // keep keyboard shortcuts (Delete, Ctrl+Z, arrows) working by focusing the scroll surface.
    const focusSurface = () => this.scroll.focus({ preventScroll: true });
    if (DRAW_TOOLS.includes(this.tool)) {
      if (!o) return;
      e.preventDefault();
      focusSurface();
      // A click outside an open text box only finishes that box (committing it may also switch tools).
      const textOpen = !!this.editor && !this.editor.el.classList.contains('snx-pdf-popup');
      this.closeEditor();
      if (textOpen) return;
      this.create(o, e);
      return;
    }
    if (this.tool !== 'select') return;
    const handle = target.closest('[data-handle]') as SVGElement | null;
    const node = target.closest('[data-annot-id]') as SVGElement | null;
    if (handle && o && this.layer.selected) {
      e.preventDefault();
      focusSurface();
      this.drag(o, e, handle.dataset['handle'] as Handle);
    } else if (node && o) {
      const id = node.dataset['annotId']!;
      e.preventDefault();
      focusSurface();
      this.closeEditor();
      this.layer.select(id);
      const a = this.layer.store.get(id);
      if (a && this.layer.canMove(a)) this.drag(o, e, null);
      else if (a?.kind === 'note') this.openNote(a);
    } else if (this.layer.selected) this.layer.select(null);
  };

  private onDblClick = (e: MouseEvent): void => {
    if (this.readOnly || this.tool !== 'select') return;
    // Pointer capture during the first click retargets dblclick to the content: hit-test instead.
    const hit = document.elementFromPoint(e.clientX, e.clientY) ?? (e.target as Element);
    const node = hit.closest('[data-annot-id]') as SVGElement | null;
    const a = node ? this.layer.store.get(node.dataset['annotId']!) : undefined;
    if (!a) return;
    if (a.kind === 'freetext' && !a.locked) this.editFreeText(a);
    else this.openNote(a);
  };

  private onPointerUp = (): void => {
    if (this.readOnly || !MARKUP_KINDS.includes(this.tool as AnnotKind)) return;
    // Let the browser finish updating the selection first.
    setTimeout(() => this.markupSelection(this.tool as AnnotKind), 0);
  };

  /** Create markup annotations from the current text selection. Returns how many were made. */
  markupSelection(kind: AnnotKind): number {
    if (this.readOnly) return 0;
    const sel = document.getSelection();
    if (!sel || sel.isCollapsed || !sel.rangeCount) return 0;
    const range = sel.getRangeAt(0);
    const made: Annot[] = [];
    for (const o of this.layer.overlays.values()) {
      const textDiv = o.view.el.querySelector('.snx-pdf-text');
      if (!textDiv || !range.intersectsNode(textDiv)) continue;
      const f = this.layer.frame(o);
      const rects: Rect[] = [];
      const walker = document.createTreeWalker(textDiv, NodeFilter.SHOW_TEXT);
      const sub = document.createRange();
      for (let n = walker.nextNode() as Text | null; n; n = walker.nextNode() as Text | null) {
        if (!range.intersectsNode(n) || !n.data.trim()) continue;
        const start = n === range.startContainer ? range.startOffset : 0;
        const end = n === range.endContainer ? range.endOffset : n.length;
        if (end <= start) continue;
        sub.setStart(n, start);
        sub.setEnd(n, end);
        for (const r of sub.getClientRects()) if (r.width > 0.5 && r.height > 0.5) rects.push(clientRectToPdf(f, r));
      }
      const quads = mergeLineRects(rects);
      if (!quads.length) continue;
      const a = this.base(kind, o.key);
      a.quads = quads;
      // Like Acrobat, a markup's comment starts empty: the marked text is not the user's comment.
      const st = this.styleFor(kind);
      a.color = st.color;
      made.push(normalize(a));
    }
    if (!made.length) return 0;
    const add = () => made.forEach((a) => this.layer.store.add(a));
    if (made.length > 1) this.layer.store.transact(add);
    else add();
    sel.removeAllRanges();
    return made.length;
  }

  private create(o: Overlay, e: PointerEvent): void {
    const f = this.layer.frame(o);
    const [x, y] = clientToPdf(f, e.clientX, e.clientY);
    const tool = this.tool;
    if (tool === 'note') {
      const a = this.base('note', o.key);
      a.rect = [x, y - NOTE_SIZE, x + NOTE_SIZE, y];
      this.layer.store.add(a);
      this.layer.select(a.id);
      this.openNote(this.layer.store.get(a.id)!);
      return;
    }
    if (tool === 'stamp') {
      const a = this.base('stamp', o.key);
      a.label = this.stamp;
      a.color = stampColor(this.stamp);
      const w = Math.max(90, this.stamp.length * 15);
      const hgt = 34;
      a.rect = [x - w / 2, y - hgt / 2, x + w / 2, y + hgt / 2];
      a.fontSize = stampFontSize(this.stamp, a.rect);
      this.layer.store.add(a);
      this.layer.select(a.id);
      this.setTool('select');
      return;
    }
    if (tool === 'signature') {
      if (!this.signature) {
        void this.newSignature();
        return;
      }
      const a = this.base('ink', o.key);
      a.paths = placeSignature(this.signature, x, y, 150);
      a.width = 1.5;
      a.color = this.styleFor('signature').color;
      a.contents = this.host.t('Signature');
      this.layer.store.add(a);
      this.layer.select(a.id);
      this.setTool('select');
      return;
    }
    if (tool === 'freetext') {
      const a = this.base('freetext', o.key);
      a.fontSize = this.fontSize;
      a.rect = [x, y - this.fontSize * 2.4, x + 200, y];
      this.editFreeText(a, true);
      return;
    }
    if (SKETCH_TOOLS.includes(tool)) this.sketch(o, f, e, x, y);
  }

  /** Ink strokes and drag-to-size shapes, previewed in place. */
  private sketch(o: Overlay, f: PageFrame, e: PointerEvent, x0: number, y0: number): void {
    const tool = this.tool as AnnotKind;
    const a = this.base(tool, o.key);
    const pts = [x0, y0];
    let x1 = x0,
      y1 = y0;
    const preview = svgEl('g', { class: 'snx-pdf-annot-preview' });
    o.svg.append(preview);
    const el = e.currentTarget as HTMLElement;
    el.setPointerCapture?.(e.pointerId);
    let queued = false;
    const draw = () => {
      queued = false;
      let tmp: Annot;
      if (tool === 'ink') {
        preview.replaceChildren(
          svgEl('path', { d: pathD(o.space, pts), stroke: a.color, 'stroke-width': a.width, fill: 'none', 'stroke-linecap': 'round', 'stroke-linejoin': 'round' })
        );
        return;
      }
      if (tool === 'line' || tool === 'arrow') tmp = normalize({ ...a, line: [x0, y0, x1, y1] });
      else tmp = { ...a, rect: [Math.min(x0, x1), Math.min(y0, y1), Math.max(x0, x1), Math.max(y0, y1)] };
      preview.replaceChildren(renderAnnot(tmp, o.space));
    };
    const move = (m: PointerEvent) => {
      for (const ev of m.getCoalescedEvents?.() ?? [m]) {
        const p = clientToPdf(f, ev.clientX, ev.clientY);
        if (tool === 'ink') pts.push(p[0], p[1]);
        [x1, y1] = p;
      }
      if (!queued) {
        queued = true;
        requestAnimationFrame(draw);
      }
    };
    const up = () => {
      el.removeEventListener('pointermove', move);
      el.removeEventListener('pointerup', up);
      el.removeEventListener('pointercancel', up);
      preview.remove();
      const unit = this.layer.unitOf(o);
      if (tool === 'ink') {
        a.paths = [simplifyPath(pts, unit * 0.75)];
      } else if (tool === 'line' || tool === 'arrow') {
        if (Math.hypot(x1 - x0, y1 - y0) < 4 * unit) return;
        a.line = [x0, y0, x1, y1];
      } else {
        let r: Rect = [Math.min(x0, x1), Math.min(y0, y1), Math.max(x0, x1), Math.max(y0, y1)];
        // A click without drag makes a default-sized shape.
        if (r[2] - r[0] < 4 * unit && r[3] - r[1] < 4 * unit) r = [x0, y0 - 40, x0 + 60, y0];
        a.rect = r;
      }
      this.layer.store.add(a);
    };
    el.addEventListener('pointermove', move);
    el.addEventListener('pointerup', up);
    el.addEventListener('pointercancel', up);
    draw();
  }

  /** Move (handle = null) or resize the selected annotation. */
  private drag(o: Overlay, e: PointerEvent, handle: Handle | null): void {
    const a = this.selectedAnnot();
    if (!a || (handle && !canResize(a))) return;
    const f = this.layer.frame(o);
    const [sx, sy] = clientToPdf(f, e.clientX, e.clientY);
    const el = e.currentTarget as HTMLElement;
    el.setPointerCapture?.(e.pointerId);
    let dx = 0,
      dy = 0,
      moved = false,
      queued = false;
    const cx0 = e.clientX,
      cy0 = e.clientY;
    const node = () => o.nodes.get(a.id);
    const apply = (): Annot => (handle ? resize(a, resizeRect(a.rect, handle, dx, dy)) : translate(a, dx, dy));
    let ended = false;
    const paint = () => {
      queued = false;
      // A frame queued by the last move can fire after release: the store has repainted by then.
      if (ended) return;
      if (!handle) {
        const tr = `translate(${dx.toFixed(2)} ${(-dy).toFixed(2)})`;
        node()?.setAttribute('transform', tr);
        o.svg.querySelector('.snx-pdf-annot-sel')?.setAttribute('transform', tr);
        return;
      }
      const tmp = apply();
      const g = renderAnnot(tmp, o.space);
      g.classList.add('selected');
      node()?.replaceWith(g);
      o.nodes.set(a.id, g);
      o.svg.querySelector('.snx-pdf-annot-sel')?.replaceWith(renderSelection(tmp, o.space, this.layer.unitOf(o), true));
    };
    const move = (m: PointerEvent) => {
      if (!moved && Math.hypot(m.clientX - cx0, m.clientY - cy0) < 3) return;
      moved = true;
      const [px, py] = clientToPdf(f, m.clientX, m.clientY);
      dx = px - sx;
      dy = py - sy;
      if (!queued) {
        queued = true;
        requestAnimationFrame(paint);
      }
    };
    const up = () => {
      ended = true;
      el.removeEventListener('pointermove', move);
      el.removeEventListener('pointerup', up);
      el.removeEventListener('pointercancel', up);
      if (!moved) {
        if (a.kind === 'note') this.openNote(a);
        return;
      }
      this.layer.store.update(apply());
    };
    el.addEventListener('pointermove', move);
    el.addEventListener('pointerup', up);
    el.addEventListener('pointercancel', up);
  }

  // ---------- editors ----------

  closeEditor(): void {
    const ed = this.editor;
    this.editor = null;
    ed?.close();
  }

  private clientBox(a: Annot): { left: number; top: number; width: number; height: number } | null {
    const o = this.layer.overlays.get(a.page);
    if (!o) return null;
    const f = this.layer.frame(o);
    const pts = [
      [a.rect[0], a.rect[1]],
      [a.rect[2], a.rect[3]],
    ].map(([x, y]) => {
      const [x1, y1, x2, y2] = f.view;
      const fx = (x - x1) / (x2 - x1);
      const fy = (y2 - y) / (y2 - y1);
      return [fx, fy];
    });
    // Editors are axis-aligned; for rotated pages place them at the annotation's screen bounds.
    const sel = o.nodes.get(a.id)?.getBoundingClientRect();
    if (sel && f.rot % 360 !== 0) return { left: sel.left, top: sel.top, width: sel.width, height: sel.height };
    const [[u0, v1], [u1, v0]] = pts;
    return { left: f.box.left + u0 * f.box.width, top: f.box.top + v0 * f.box.height, width: (u1 - u0) * f.box.width, height: (v1 - v0) * f.box.height };
  }

  openNote(a: Annot): void {
    this.closeEditor();
    const box = this.clientBox(a);
    if (!box) return;
    const at = placementOf(this.content, { left: box.left + box.width + 6, top: box.top });
    const id = a.id;
    this.editor = openNotePopup(this.content, at, a, this.host.t, this.readOnly || !!a.locked, {
      onText: (text) => {
        const cur = this.layer.store.get(id);
        if (cur) this.layer.store.update({ ...cur, contents: text }, 'note-text-' + id);
      },
      onDelete: () => {
        this.layer.select(null);
        this.layer.store.remove(id);
      },
      onClose: () => {
        if (this.editor?.el.classList.contains('snx-pdf-popup')) this.editor = null;
      },
    });
  }

  private editFreeText(a: Annot, isNew = false): void {
    this.closeEditor();
    const o = this.layer.overlays.get(a.page);
    if (!o) return;
    const box = this.clientBox(a) ?? { left: 0, top: 0, width: 200, height: 40 };
    const unitPx = 1 / this.layer.unitOf(o);
    const at = placementOf(this.content, box);
    const node = o.nodes.get(a.id);
    node?.classList.add('snx-pdf-editing');
    this.editor = openTextEditor(this.content, at, { fontPx: (a.fontSize ?? 12) * unitPx, color: a.color }, a.contents, this.host.t, (text) => {
      node?.classList.remove('snx-pdf-editing');
      this.editor = null;
      if (isNew) {
        if (!text.trim()) return;
        const lines = text.split('\n').length;
        const fs = a.fontSize ?? 12;
        const hgt = Math.max(a.rect[3] - a.rect[1], lines * fs * 1.2 + 6);
        this.layer.store.add({ ...a, contents: text, rect: [a.rect[0], a.rect[3] - hgt, a.rect[2], a.rect[3]] });
        this.layer.select(a.id);
        this.setTool('select');
      } else if (text !== a.contents) {
        if (!text.trim()) this.layer.store.remove(a.id);
        else this.layer.store.update({ ...a, contents: text });
      }
    });
  }

  // ---------- keyboard ----------

  /** Returns true when the key was consumed. */
  handleKey(e: KeyboardEvent): boolean {
    if (this.readOnly) return false;
    const a = this.selectedAnnot();
    if (e.key === 'Escape') {
      if (a) this.layer.select(null);
      else if (this.tool !== 'select') this.setTool('select');
      else return false;
      return true;
    }
    if (!a) return false;
    if (e.key === 'Delete' || e.key === 'Backspace') return this.deleteSelected();
    const step = e.shiftKey ? 10 : 1;
    const d: Record<string, [number, number]> = { ArrowLeft: [-step, 0], ArrowRight: [step, 0], ArrowUp: [0, step], ArrowDown: [0, -step] };
    const v = d[e.key];
    if (v && this.layer.canMove(a)) {
      this.layer.store.update(translate(a, v[0], v[1]), 'nudge-' + a.id);
      return true;
    }
    return false;
  }

  destroy(): void {
    this.closeEditor();
    this.content.removeEventListener('pointerdown', this.onPointerDown);
    this.content.removeEventListener('dblclick', this.onDblClick);
    this.content.removeEventListener('pointerup', this.onPointerUp);
  }
}
