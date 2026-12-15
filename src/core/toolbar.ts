import { h } from './dom';

/** Shared ribbon-style toolbar. Every editor builds its toolbar from these so they look alike. */
export interface ToolButton {
  id: string;
  label: string; // English; passed through t()
  icon?: string; // a short glyph or inline SVG string
  toggle?: boolean;
  run: () => void;
}

export interface ToolSelect {
  id: string;
  label: string;
  options: { value: string; label: string }[];
  run: (value: string) => void;
  width?: number;
}

export type ToolItem = ToolButton | ToolSelect | 'sep' | { id: string; color: true; label: string; run: (v: string) => void };

export class Toolbar {
  readonly el: HTMLElement;
  private items = new Map<string, HTMLElement>();

  constructor(private t: (s: string) => string = (s) => s) {
    this.el = h('div', { class: 'snx-toolbar', role: 'toolbar' });
  }

  group(items: ToolItem[]): this {
    const g = h('div', { class: 'snx-tb-group' });
    for (const it of items) {
      if (it === 'sep') {
        g.append(h('span', { class: 'snx-tb-sep' }));
      } else if ('options' in it) {
        const s = h('select', { class: 'snx-tb-select', title: this.t(it.label), 'aria-label': this.t(it.label) });
        if (it.width) s.style.width = it.width + 'px';
        for (const o of it.options) s.append(h('option', { value: o.value }, this.t(o.label)));
        s.addEventListener('change', () => it.run(s.value));
        this.items.set(it.id, s);
        g.append(s);
      } else if ('color' in it) {
        const c = h('input', { type: 'color', class: 'snx-tb-color', title: this.t(it.label), 'aria-label': this.t(it.label) });
        c.addEventListener('input', () => it.run(c.value));
        this.items.set(it.id, c);
        g.append(c);
      } else {
        const b = h('button', { type: 'button', class: 'snx-tb-btn', title: this.t(it.label), 'aria-label': this.t(it.label) });
        b.innerHTML = it.icon ?? '';
        if (!it.icon) b.textContent = this.t(it.label);
        // mousedown would steal focus/selection from the document surface.
        b.addEventListener('mousedown', (e) => e.preventDefault());
        b.addEventListener('click', () => it.run());
        this.items.set(it.id, b);
        g.append(b);
      }
    }
    this.el.append(g);
    return this;
  }

  setActive(id: string, on: boolean): void {
    this.items.get(id)?.classList.toggle('active', on);
    this.items.get(id)?.setAttribute('aria-pressed', String(on));
  }
  setValue(id: string, v: string): void {
    const e = this.items.get(id) as HTMLSelectElement | HTMLInputElement | undefined;
    if (e && e.value !== v) e.value = v;
  }
  setDisabled(id: string, off: boolean): void {
    const e = this.items.get(id) as HTMLButtonElement | undefined;
    if (e) e.disabled = off;
  }
  get(id: string): HTMLElement | undefined {
    return this.items.get(id);
  }
}
