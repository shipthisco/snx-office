/**
 * Fillable form layer: native HTML inputs over the widget rectangles of *live* pages only (native
 * IME, spellcheck, accessibility). The canvas leaves widgets out (AnnotationMode.ENABLE_FORMS), so
 * the inputs are the field's look on screen. Values live in FormStore; widgets of the same field on
 * other pages update through its change event. The PDF's own JavaScript is never run.
 */
import { h } from '../../core/dom';
import type { PageView } from '../page-view';
import type { PDFPageProxy } from '../pdfjs';
import type { Viewer } from '../viewer';
import { pageAnnotations } from '../annots/data';
import { rgbToHex, type Rect } from '../annots/model';
import type { PdfjsAnnot } from '../annots/import';
import { fieldKey, type FieldType, type FieldValue, type FormStore } from './store';

type FieldEl = HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement;

interface Widget {
  name: string;
  type: FieldType;
  el: FieldEl;
  /** "on" value for checkboxes and radio buttons. */
  on?: string;
  /** Read-only in the file itself. */
  locked: boolean;
}

interface FormOverlay {
  view: PageView;
  div: HTMLDivElement;
  widgets: Widget[];
}

export function fieldTypeOf(a: PdfjsAnnot): FieldType | null {
  if (a.fieldType === 'Tx') return 'text';
  if (a.fieldType === 'Btn') {
    if (a.checkBox) return 'checkbox';
    if (a.radioButton) return 'radio';
    return null;
  }
  if (a.fieldType === 'Ch') return a.combo ? 'combo' : 'list';
  return null;
}

export function initialValue(a: PdfjsAnnot, type: FieldType): FieldValue {
  const v = a.fieldValue;
  if (type === 'combo' || type === 'list') return Array.isArray(v) ? v.slice() : v ? [v] : [];
  if (type === 'checkbox' || type === 'radio') return typeof v === 'string' && v ? v : 'Off';
  return Array.isArray(v) ? v.join('\n') : (v ?? '');
}

export class FormLayer {
  private overlays = new Map<number, FormOverlay>();
  private offs: (() => void)[] = [];

  constructor(private viewer: Viewer, private store: FormStore) {
    this.offs.push(
      viewer.events.on('pagelayers', ({ view, page, rot }) => void this.attach(view, page, rot)),
      viewer.events.on('pagerelease', ({ view }) => this.detach(view.key)),
      store.events.on('change', ({ name }) => this.sync(name))
    );
  }

  private async attach(view: PageView, page: PDFPageProxy, rot: number): Promise<void> {
    const key = view.key;
    const cur = this.overlays.get(key);
    if (cur && cur.view === view && cur.div.isConnected) {
      cur.div.dataset['mainRotation'] = String(rot);
      return;
    }
    const entry = this.viewer.entries.find((e) => e.key === key);
    // Fields of merged files are fillable too, in their own namespace (same names, different fields).
    if (!entry || entry.blank) return;
    const src = entry.src;
    const annots = await pageAnnotations(page);
    const widgets = annots.filter((a) => a.annotationType === 20 && a.fieldName && !a.hidden && fieldTypeOf(a));
    if (!widgets.length || this.overlays.has(key) || !view.hasContent) return;
    const [x1, y1, x2, y2] = page.view;
    const W = x2 - x1;
    const H = y2 - y1;
    const div = h('div', { class: 'snx-pdf-form', 'data-testid': 'pdf-form-layer', 'data-main-rotation': String(rot) });
    div.style.width = `calc(var(--total-scale-factor) * ${W}px)`;
    div.style.height = `calc(var(--total-scale-factor) * ${H}px)`;
    const o: FormOverlay = { view, div, widgets: [] };
    for (const a of widgets) {
      const w = this.build(a, [x1, y1, x2, y2], src);
      if (!w) continue;
      o.widgets.push(w);
      div.append(w.el);
      this.fill(w);
    }
    view.el.append(div);
    this.overlays.set(key, o);
  }

  private build(a: PdfjsAnnot, view: Rect, src: number): Widget | null {
    const type = fieldTypeOf(a)!;
    const name = fieldKey(src, a.fieldName!);
    this.store.seed(name, type, initialValue(a, type), { name: a.fieldName!, src });
    const [vx1, vy1, vx2, vy2] = view;
    const W = vx2 - vx1;
    const H = vy2 - vy1;
    const r = a.rect!;
    const left = Math.min(r[0], r[2]);
    const top = Math.max(r[1], r[3]);
    const wPt = Math.abs(r[2] - r[0]);
    const hPt = Math.abs(r[3] - r[1]);
    const ro = !!a.readOnly || this.store.isReadOnly;
    let el: FieldEl;
    let on: string | undefined;
    const label = a.fieldName ?? '';
    if (type === 'text') {
      if (a.multiLine) el = h('textarea', {});
      else el = h('input', { type: a.password ? 'password' : 'text' });
      if (a.maxLen) (el as HTMLInputElement).maxLength = a.maxLen;
      el.addEventListener('input', () => this.store.set(name, (el as HTMLInputElement).value, name));
      const da = a.defaultAppearanceData?.fontSize || 0;
      // pdf.js reports auto-size (DA 0) as the size that fills the box height; Acrobat uses ~12 pt
      // for multi-line auto text, so large sizes in multi-line boxes are treated as auto.
      const size = a.multiLine ? (da && da <= 14 ? da : 12) : Math.max(4, Math.min(da || hPt * 0.65, hPt * 0.8));
      el.style.fontSize = `calc(var(--total-scale-factor) * ${size}px)`;
      el.style.textAlign = a.textAlignment === 1 ? 'center' : a.textAlignment === 2 ? 'right' : 'left';
      if (a.defaultAppearanceData?.fontColor) el.style.color = rgbToHex(a.defaultAppearanceData.fontColor);
    } else if (type === 'checkbox' || type === 'radio') {
      on = (type === 'radio' ? a.buttonValue : a.exportValue) || 'Yes';
      const input = h('input', { type });
      if (type === 'radio') input.name = 'snx-radio-' + name.replace('\u0000', ':');
      input.addEventListener('change', () => {
        const cur = this.store.get(name);
        if (type === 'checkbox') this.store.set(name, input.checked ? on! : 'Off');
        else if (input.checked && cur !== on) this.store.set(name, on!);
      });
      el = input;
    } else {
      const sel = h('select', {});
      if (type === 'list') {
        sel.size = Math.max(2, Math.min(a.options?.length ?? 2, 8));
        sel.multiple = !!a.multiSelect;
      } else sel.append(h('option', { value: '' }, ''));
      for (const op of a.options ?? []) sel.append(h('option', { value: op.exportValue }, op.displayValue || op.exportValue));
      sel.addEventListener('change', () => this.store.set(name, [...sel.selectedOptions].map((x) => x.value).filter((x) => x !== '')));
      const da = a.defaultAppearanceData?.fontSize || 0;
      const fit = type === 'list' ? 12 : hPt * 0.7;
      sel.style.fontSize = `calc(var(--total-scale-factor) * ${da && da <= fit ? da : Math.max(4, Math.min(fit, 12))}px)`;
      el = sel;
    }
    el.classList.add('snx-pdf-form-field', 'snx-pdf-form-' + type);
    el.dataset['testid'] = 'pdf-field';
    el.dataset['fieldName'] = a.fieldName!;
    if (src) el.dataset['src'] = String(src);
    el.setAttribute('aria-label', label);
    el.title = label;
    el.disabled = ro;
    const s = el.style;
    s.left = ((left - vx1) / W) * 100 + '%';
    s.top = ((vy2 - top) / H) * 100 + '%';
    s.width = (wPt / W) * 100 + '%';
    s.height = (hPt / H) * 100 + '%';
    const bg = a.backgroundColor;
    if (bg && bg.length >= 3) s.backgroundColor = rgbToHex(bg);
    else if (a.hasOwnCanvas) s.backgroundColor = '#fff';
    if (a.borderColor && a.borderColor.length >= 3) s.borderColor = rgbToHex(a.borderColor);
    el.addEventListener('keydown', (e) => e.stopPropagation());
    return { name, type, el, on, locked: !!a.readOnly };
  }

  private fill(w: Widget): void {
    const v = this.store.get(w.name);
    if (w.type === 'text') {
      const s = typeof v === 'string' ? v : '';
      if ((w.el as HTMLInputElement).value !== s) (w.el as HTMLInputElement).value = s;
    } else if (w.type === 'checkbox' || w.type === 'radio') (w.el as HTMLInputElement).checked = v === w.on;
    else {
      const set = new Set(Array.isArray(v) ? v : v ? [v] : []);
      const sel = w.el as HTMLSelectElement;
      for (const op of sel.options) op.selected = set.has(op.value);
      if (w.type === 'combo' && !set.size) sel.value = '';
    }
  }

  /** Update every visible widget of one field (O(widgets on live pages)). */
  private sync(name: string): void {
    for (const o of this.overlays.values()) for (const w of o.widgets) if (w.name === name) this.fill(w);
  }

  setReadOnly(on: boolean): void {
    for (const o of this.overlays.values()) for (const w of o.widgets) w.el.disabled = on || w.locked;
  }

  private detach(key: number): void {
    const o = this.overlays.get(key);
    if (!o) return;
    o.div.remove();
    this.overlays.delete(key);
  }

  destroy(): void {
    this.offs.forEach((f) => f());
    for (const o of this.overlays.values()) o.div.remove();
    this.overlays.clear();
  }
}
