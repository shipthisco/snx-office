/**
 * Sheet-tab interactions on top of the shell's SheetTabs: add (+), rename (double-click, inline),
 * delete / duplicate / hide / move via a context menu, and reorder by dragging.
 */
import { h } from '../../core/dom';
import type { SheetTabs } from '../view/chrome';
import type { Workbook } from '../model';
import type { StructureOps } from './structure';
import { confirmDeleteSheet, popupMenu, type MenuEntry } from './menu';

type T = (s: string) => string;

export interface TabsHost {
  wb(): Workbook;
  host(): HTMLElement;
  canEdit(): boolean;
  show(index: number): void;
  message(text: string): void;
  unhideSheet(index: number): void;
  hideSheet(index: number): void;
}

export class TabsUi {
  private drag: { from: number; x: number; moved: boolean; el: HTMLElement } | null = null;
  private suppressClick = false;

  constructor(private tabs: SheetTabs, private t: T, private st: StructureOps, private a: TabsHost) {
    const add = h('button', { type: 'button', class: 'snx-xlsx-tabadd snx-edit-only', title: t('Add sheet'), 'aria-label': t('Add sheet'), 'data-testid': 'xlsx-sheet-add' }, '+');
    add.addEventListener('mousedown', (e) => e.preventDefault());
    add.addEventListener('click', () => {
      const s = this.st.addSheet();
      if (s) this.a.show(this.a.wb().sheets.indexOf(s));
    });
    tabs.actions.append(add);
    const el = tabs.el;
    el.addEventListener('dblclick', (e) => {
      const tab = this.tabOf(e.target);
      if (tab && this.a.canEdit()) this.rename(+tab.dataset['index']!, tab);
    });
    el.addEventListener('contextmenu', (e) => {
      const tab = this.tabOf(e.target);
      if (!tab) return;
      e.preventDefault();
      const i = +tab.dataset['index']!;
      this.a.show(i);
      this.menu(i, e.clientX, e.clientY);
    });
    el.addEventListener('pointerdown', (e) => {
      const tab = this.tabOf(e.target);
      if (!tab || e.button !== 0 || !this.a.canEdit()) return;
      this.drag = { from: +tab.dataset['index']!, x: e.clientX, moved: false, el: tab };
      window.addEventListener('pointermove', this.onMove);
      window.addEventListener('pointerup', this.onUp);
    });
    // Swallow the click that ends a drag.
    el.addEventListener('click', (e) => {
      if (this.suppressClick) {
        e.stopPropagation();
        e.preventDefault();
        this.suppressClick = false;
      }
    }, true);
  }

  private tabOf(target: EventTarget | null): HTMLElement | null {
    return (target as HTMLElement | null)?.closest?.('.snx-xlsx-tab') as HTMLElement | null;
  }

  private onMove = (e: PointerEvent): void => {
    const d = this.drag;
    if (!d) return;
    if (!d.moved && Math.abs(e.clientX - d.x) < 6) return;
    d.moved = true;
    d.el.classList.add('dragging');
    const target = this.dropIndex(e.clientX);
    for (const t of Array.from(this.tabs.el.querySelectorAll<HTMLElement>('.snx-xlsx-tab'))) t.classList.toggle('drop-before', +t.dataset['index']! === target);
  };

  private onUp = (e: PointerEvent): void => {
    window.removeEventListener('pointermove', this.onMove);
    window.removeEventListener('pointerup', this.onUp);
    const d = this.drag;
    this.drag = null;
    if (!d || !d.moved) return;
    this.suppressClick = true;
    setTimeout(() => (this.suppressClick = false), 0);
    for (const t of Array.from(this.tabs.el.querySelectorAll<HTMLElement>('.snx-xlsx-tab'))) t.classList.remove('drop-before', 'dragging');
    let to = this.dropIndex(e.clientX);
    if (to > d.from) to--;
    if (to !== d.from && this.st.moveSheet(d.from, to)) this.a.show(to);
  };

  /** Workbook index before which a dragged tab would land. */
  private dropIndex(x: number): number {
    const tabs = Array.from(this.tabs.el.querySelectorAll<HTMLElement>('.snx-xlsx-tab'));
    for (const t of tabs) {
      const r = t.getBoundingClientRect();
      if (x < r.left + r.width / 2) return +t.dataset['index']!;
    }
    return this.a.wb().sheets.length;
  }

  /** Inline rename editor over the tab. */
  rename(index: number, tab?: HTMLElement): void {
    const wb = this.a.wb();
    const sheet = wb.sheets[index];
    if (!sheet) return;
    tab ??= this.tabs.el.querySelector<HTMLElement>(`.snx-xlsx-tab[data-index="${index}"]`) ?? undefined;
    if (!tab) return;
    const input = h('input', { type: 'text', class: 'snx-xlsx-tabinput', value: sheet.name, 'data-testid': 'xlsx-sheet-rename-input', 'aria-label': this.t('Sheet name'), maxLength: 31 });
    const r = tab.getBoundingClientRect();
    const hr = this.a.host().getBoundingClientRect();
    input.style.left = r.left - hr.left + 'px';
    input.style.top = r.top - hr.top + 'px';
    input.style.width = Math.max(r.width, 80) + 'px';
    input.style.height = r.height + 'px';
    this.a.host().append(input);
    input.focus();
    input.select();
    let done = false;
    const finish = (ok: boolean): void => {
      if (done) return;
      done = true;
      const name = input.value;
      input.remove();
      if (ok && name.trim() !== sheet.name) {
        const err = this.st.renameSheet(wb.sheets.indexOf(sheet), name);
        if (err) this.a.message(err);
      }
      this.a.show(wb.sheets.indexOf(sheet));
    };
    input.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') finish(true);
      else if (e.key === 'Escape') finish(false);
    });
    input.addEventListener('blur', () => finish(true));
  }

  private menu(i: number, x: number, y: number): void {
    const wb = this.a.wb();
    const edit = this.a.canEdit();
    const hidden = wb.sheets.map((s, k) => ({ s, k })).filter((x) => x.s.state === 'hidden');
    const items: MenuEntry[] = [
      { id: 'insert', label: 'Insert sheet', disabled: !edit, run: () => {
        const s = this.st.addSheet(i + 1);
        if (s) this.a.show(wb.sheets.indexOf(s));
      } },
      { id: 'duplicate', label: 'Duplicate', disabled: !edit, run: () => {
        const s = this.st.duplicateSheet(i);
        if (s) this.a.show(wb.sheets.indexOf(s));
      } },
      { id: 'rename', label: 'Rename', disabled: !edit, run: () => this.rename(i) },
      { id: 'delete', label: 'Delete', disabled: !edit, run: () => {
        const sheet = wb.sheets[i];
        if (!sheet) return;
        void confirmDeleteSheet(this.a.host(), this.t, sheet).then((ok) => {
          const at = wb.sheets.indexOf(sheet);
          if (ok && at >= 0 && this.st.deleteSheet(at)) this.a.show(wb.activeSheet);
        });
      } },
      'sep',
      { id: 'left', label: 'Move left', disabled: !edit || i === 0, run: () => this.st.moveSheet(i, i - 1) && this.a.show(i - 1) },
      { id: 'right', label: 'Move right', disabled: !edit || i >= wb.sheets.length - 1, run: () => this.st.moveSheet(i, i + 1) && this.a.show(i + 1) },
      'sep',
      { id: 'hide', label: 'Hide', disabled: !edit, run: () => this.a.hideSheet(i) },
    ];
    for (const hs of hidden) items.push({ id: 'unhide-' + hs.k, label: `${this.t('Unhide')} "${hs.s.name}"`, disabled: !edit, run: () => this.a.unhideSheet(hs.k) });
    popupMenu(this.a.host(), x, y, items, this.t, 'xlsx-tab-menu');
  }
}
