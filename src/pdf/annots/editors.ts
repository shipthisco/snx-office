/**
 * Small HTML editors that float over the page: the sticky-note popup (author, date, text) and the
 * free-text box editor. They live in the scroll content so they scroll with the page; only one is
 * open at a time and they close on zoom or page changes.
 */
import { h } from '../../core/dom';
import type { Annot } from './model';

export interface Placement {
  /** Position relative to the content element (CSS px). */
  left: number;
  top: number;
  width?: number;
  height?: number;
}

export function placementOf(content: HTMLElement, client: { left: number; top: number; width?: number; height?: number }): Placement {
  const c = content.getBoundingClientRect();
  return { left: client.left - c.left, top: client.top - c.top, width: client.width, height: client.height };
}

export function formatDate(iso: string): string {
  if (!iso) return '';
  const d = new Date(iso);
  return Number.isNaN(d.getTime()) ? '' : d.toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' });
}

export interface OpenEditor {
  el: HTMLElement;
  /** Commit pending text and close. */
  close(): void;
}

/** Sticky note popup. `onText` fires as the user types (store merges it into one undo step). */
export function openNotePopup(
  host: HTMLElement,
  at: Placement,
  a: Annot,
  t: (s: string) => string,
  readOnly: boolean,
  cb: { onText(text: string): void; onDelete(): void; onClose(): void }
): OpenEditor {
  const area = h('textarea', {
    class: 'snx-pdf-popup-text',
    'data-testid': 'pdf-note-text',
    'aria-label': t('Comment'),
    placeholder: t('Add a comment…'),
    readOnly,
  });
  area.value = a.contents;
  let closed = false;
  const close = () => {
    if (closed) return;
    closed = true;
    el.remove();
    cb.onClose();
  };
  area.addEventListener('input', () => cb.onText(area.value));
  area.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Escape') close();
  });
  const header = h(
    'div',
    { class: 'snx-pdf-popup-head' },
    h('strong', { class: 'snx-pdf-popup-author' }, a.author || t('Unknown author')),
    h('span', { class: 'snx-pdf-popup-date' }, formatDate(a.modified || a.created))
  );
  const buttons = h('div', { class: 'snx-pdf-popup-buttons' });
  if (!readOnly)
    buttons.append(
      h('button', { type: 'button', class: 'snx-pdf-btn', 'data-testid': 'pdf-note-delete', onclick: () => (cb.onDelete(), close()) }, t('Delete'))
    );
  buttons.append(h('button', { type: 'button', class: 'snx-pdf-btn primary', 'data-testid': 'pdf-note-close', onclick: close }, t('Close')));
  const el = h('div', { class: 'snx-pdf-popup', 'data-testid': 'pdf-note-popup', role: 'dialog', 'aria-label': t('Comment') }, header, area, buttons);
  el.style.left = at.left + 'px';
  el.style.top = at.top + 'px';
  el.addEventListener('pointerdown', (e) => e.stopPropagation());
  host.append(el);
  if (!readOnly) queueMicrotask(() => area.focus());
  return { el, close };
}

/** Free-text box editor; commits on blur, Ctrl/Cmd+Enter or Escape. Empty text cancels. */
export function openTextEditor(
  host: HTMLElement,
  at: Placement,
  style: { fontPx: number; color: string },
  initial: string,
  t: (s: string) => string,
  onCommit: (text: string) => void
): OpenEditor {
  const ta = h('textarea', { class: 'snx-pdf-freetext-editor', 'data-testid': 'pdf-freetext-editor', 'aria-label': t('Text box') });
  ta.value = initial;
  const s = ta.style;
  s.left = at.left + 'px';
  s.top = at.top + 'px';
  s.width = Math.max(40, at.width ?? 160) + 'px';
  s.height = Math.max(style.fontPx * 1.6, at.height ?? 40) + 'px';
  s.fontSize = style.fontPx + 'px';
  s.color = style.color;
  let done = false;
  const close = () => {
    if (done) return;
    done = true;
    const v = ta.value.replace(/\s+$/, '');
    ta.remove();
    onCommit(v);
  };
  ta.addEventListener('blur', close);
  ta.addEventListener('pointerdown', (e) => e.stopPropagation());
  ta.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Escape' || (e.key === 'Enter' && (e.ctrlKey || e.metaKey))) {
      e.preventDefault();
      close();
    }
  });
  host.append(ta);
  queueMicrotask(() => {
    ta.focus();
    ta.setSelectionRange(ta.value.length, ta.value.length);
  });
  return { el: ta, close };
}
