/**
 * Small DOM widgets shared by the editing UI: popup menus (context menu, toolbar drop-downs) and
 * modal-less dialogs (prompt). Positioned inside the editor host so theme variables apply.
 */
import { h } from '../../core/dom';
import type { Sheet } from '../model';

export interface MenuItem {
  id: string;
  label: string;
  run?: () => void;
  disabled?: boolean;
  shortcut?: string;
  checked?: boolean;
  /** Custom content instead of a label (colour palettes...). */
  el?: HTMLElement;
}
export type MenuEntry = MenuItem | 'sep';

type T = (s: string) => string;

let openMenu: { el: HTMLElement; close: () => void } | null = null;

export function closeMenus(): void {
  openMenu?.close();
}

/** Open a popup menu at client coordinates (x, y) inside `host`. */
export function popupMenu(host: HTMLElement, x: number, y: number, items: MenuEntry[], t: T, testid = 'xlsx-menu', onClose?: () => void): HTMLElement {
  closeMenus();
  const el = h('div', { class: 'snx-xlsx-menu', role: 'menu', 'data-testid': testid, tabindex: '-1' });
  const buttons: HTMLButtonElement[] = [];
  for (const it of items) {
    if (it === 'sep') {
      el.append(h('div', { class: 'snx-xlsx-menu-sep', role: 'separator' }));
      continue;
    }
    if (it.el) {
      el.append(it.el);
      continue;
    }
    const b = h('button', {
      type: 'button', class: 'snx-xlsx-menu-item' + (it.checked ? ' checked' : ''), role: 'menuitem',
      'data-testid': `${testid}-${it.id}`, disabled: it.disabled ? true : undefined,
    }, h('span', { class: 'snx-xlsx-menu-check' }, it.checked ? '✓' : ''), h('span', { class: 'snx-xlsx-menu-label' }, t(it.label)), h('span', { class: 'snx-xlsx-menu-key' }, it.shortcut ?? ''));
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', () => {
      close();
      it.run?.();
    });
    buttons.push(b);
    el.append(b);
  }
  host.append(el);
  place(host, el, x, y);
  const onDoc = (e: Event): void => {
    if (!el.contains(e.target as Node)) close();
  };
  const onKey = (e: KeyboardEvent): void => {
    if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      close();
      return;
    }
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      const live = buttons.filter((b) => !b.disabled);
      const i = live.indexOf(document.activeElement as HTMLButtonElement);
      const n = live.length;
      if (n) live[i < 0 ? (e.key === 'ArrowDown' ? 0 : n - 1) : (i + (e.key === 'ArrowDown' ? 1 : -1) + n) % n]!.focus();
    }
  };
  const close = (): void => {
    if (openMenu?.el !== el) return;
    openMenu = null;
    el.remove();
    document.removeEventListener('pointerdown', onDoc, true);
    document.removeEventListener('keydown', onKey, true);
    onClose?.();
  };
  openMenu = { el, close };
  setTimeout(() => document.addEventListener('pointerdown', onDoc, true), 0);
  document.addEventListener('keydown', onKey, true);
  return el;
}

/** Keep a floating element inside the host, at client point (x, y). */
export function place(host: HTMLElement, el: HTMLElement, x: number, y: number): void {
  const hr = host.getBoundingClientRect();
  el.style.left = '0px';
  el.style.top = '0px';
  const w = el.offsetWidth;
  const ht = el.offsetHeight;
  let left = x - hr.left;
  let top = y - hr.top;
  if (left + w > hr.width) left = Math.max(0, hr.width - w - 4);
  if (top + ht > hr.height) top = Math.max(0, top - ht > 0 ? top - ht : hr.height - ht - 4);
  el.style.left = left + 'px';
  el.style.top = top + 'px';
}

/** A drop-down button for a toolbar: shows a menu below itself. */
export function menuButton(host: () => HTMLElement, label: string, icon: string, items: () => MenuEntry[], t: T, testid: string): HTMLButtonElement {
  const b = h('button', { type: 'button', class: 'snx-tb-btn snx-xlsx-ddbtn', title: t(label), 'aria-label': t(label), 'aria-haspopup': 'menu', 'data-testid': testid });
  b.innerHTML = icon + '<span class="snx-xlsx-caret">▾</span>';
  b.addEventListener('mousedown', (e) => e.preventDefault());
  b.addEventListener('click', () => {
    const r = b.getBoundingClientRect();
    popupMenu(host(), r.left, r.bottom + 2, items(), t, testid + '-menu');
  });
  return b;
}

/** A small floating dialog with a text field. Resolves to the text, or null when cancelled. */
export function promptDialog(host: HTMLElement, t: T, title: string, label: string, initial: string, testid = 'xlsx-prompt'): Promise<string | null> {
  return new Promise((resolve) => {
    const input = h('input', { type: 'text', class: 'snx-xlsx-input', value: initial, 'data-testid': `${testid}-input`, 'aria-label': t(label) });
    const ok = h('button', { type: 'button', class: 'snx-xlsx-btn primary', 'data-testid': `${testid}-ok` }, t('OK'));
    const cancel = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': `${testid}-cancel` }, t('Cancel'));
    const dlg = dialog(host, t(title), [h('label', { class: 'snx-xlsx-field' }, h('span', {}, t(label)), input)], [cancel, ok], testid);
    const done = (v: string | null): void => {
      dlg.remove();
      resolve(v);
    };
    ok.addEventListener('click', () => done(input.value));
    cancel.addEventListener('click', () => done(null));
    input.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') done(input.value);
      else if (e.key === 'Escape') done(null);
    });
    input.focus();
    input.select();
  });
}

/** A yes/no confirmation. Resolves true when the user confirms. */
export function confirmDialog(host: HTMLElement, t: T, title: string, message: string, okLabel: string, testid = 'xlsx-confirm'): Promise<boolean> {
  return new Promise((resolve) => {
    const ok = h('button', { type: 'button', class: 'snx-xlsx-btn primary', 'data-testid': `${testid}-ok` }, t(okLabel));
    const cancel = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': `${testid}-cancel` }, t('Cancel'));
    const dlg = dialog(host, t(title), [h('p', { class: 'snx-xlsx-dialog-text' }, t(message))], [cancel, ok], testid);
    const done = (v: boolean): void => {
      dlg.remove();
      resolve(v);
    };
    ok.addEventListener('click', () => done(true));
    cancel.addEventListener('click', () => done(false));
    dlg.addEventListener('keydown', (e) => {
      if (e.key === 'Enter') done(true);
      else if (e.key === 'Escape') done(false);
    });
    ok.focus();
  });
}

/** Build a floating dialog (title, body, buttons) centred near the top of the host. */
export function dialog(host: HTMLElement, title: string, body: HTMLElement[], buttons: HTMLElement[], testid: string): HTMLElement {
  host.querySelector(`[data-testid="${testid}"]`)?.remove();
  const el = h('div', { class: 'snx-dialog snx-xlsx-dialog', role: 'dialog', 'aria-label': title, 'data-testid': testid },
    h('div', { class: 'snx-xlsx-dialog-title' }, title),
    ...body,
    h('div', { class: 'snx-xlsx-dialog-buttons' }, ...buttons));
  el.addEventListener('keydown', (e) => e.stopPropagation());
  host.append(el);
  el.style.left = Math.max(8, (host.clientWidth - el.offsetWidth) / 2) + 'px';
  el.style.top = '96px';
  return el;
}

/** Excel asks before deleting a sheet that has content (the delete is undoable, but easy to miss). */
export async function confirmDeleteSheet(host: HTMLElement, t: T, sheet: Sheet): Promise<boolean> {
  sheet.ensureLoaded();
  const empty = sheet.cells.maxRow < 0 && sheet.drawings.length === 0 && sheet.comments.length === 0;
  if (empty) return true;
  return confirmDialog(host, t, 'Delete sheet', 'This sheet and all its contents will be permanently deleted. Do you want to continue?', 'Delete', 'xlsx-confirm-delete-sheet');
}
