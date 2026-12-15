/** Modal dialogs for the PDF viewer: password prompt and document properties. */
import { h } from '../core/dom';
import { PDFDateString } from 'pdfjs-dist';
import type { PDFDocumentProxy } from './pdfjs';

function modal(host: HTMLElement, testid: string, title: string, body: HTMLElement[], onClose: () => void): { root: HTMLElement; close: () => void } {
  const box = h('div', { class: 'snx-dialog snx-pdf-dialog', role: 'dialog', 'aria-modal': 'true', 'aria-label': title, 'data-testid': testid }, h('h3', { class: 'snx-pdf-dialog-title' }, title), ...body);
  const root = h('div', { class: 'snx-pdf-modal' }, box);
  const close = () => {
    root.remove();
    onClose();
  };
  root.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') {
      e.stopPropagation();
      close();
    }
  });
  host.append(root);
  return { root, close };
}

/** Resolve the password, or null if the user cancels. */
export function askPassword(host: HTMLElement, t: (s: string) => string, retry: boolean): Promise<string | null> {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (v: string | null) => {
      if (settled) return;
      settled = true;
      resolve(v);
    };
    const input = h('input', { type: 'password', class: 'snx-pdf-input', 'data-testid': 'pdf-password', autocomplete: 'off', 'aria-label': t('Password') });
    const err = retry ? h('div', { class: 'snx-pdf-error', role: 'alert' }, t('Incorrect password. Please try again.')) : null;
    const form = h(
      'form',
      { class: 'snx-pdf-pwform' },
      h('p', {}, t('This document is protected. Enter the password to open it.')),
      input,
      err ?? '',
      h(
        'div',
        { class: 'snx-pdf-dialog-buttons' },
        h('button', { type: 'button', class: 'snx-pdf-btn', 'data-testid': 'pdf-password-cancel', onclick: () => m.close() }, t('Cancel')),
        h('button', { type: 'submit', class: 'snx-pdf-btn primary', 'data-testid': 'pdf-password-submit' }, t('Open'))
      )
    );
    form.addEventListener('submit', (e) => {
      e.preventDefault();
      const v = input.value;
      settled = true;
      m.root.remove();
      resolve(v);
    });
    const m = modal(host, 'pdf-password-dialog', t('Password required'), [form], () => finish(null));
    setTimeout(() => input.focus(), 0);
  });
}

function fmtDate(s: unknown): string {
  if (typeof s !== 'string' || !s) return '';
  const d = PDFDateString.toDateObject(s);
  return d ? d.toLocaleString() : s;
}

function fmtBytes(n: number): string {
  if (n < 1024) return n + ' B';
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + ' KB';
  return (n / 1024 / 1024).toFixed(2) + ' MB';
}

export async function showProperties(host: HTMLElement, doc: PDFDocumentProxy, t: (s: string) => string, fileName: string, fileSize: number): Promise<void> {
  const { info } = await doc.getMetadata().catch(() => ({ info: {} as Record<string, unknown> }));
  const i = info as Record<string, unknown>;
  const p1 = await doc.getPage(1);
  const [x1, y1, x2, y2] = p1.view;
  const wIn = Math.abs(x2 - x1) / 72;
  const hIn = Math.abs(y2 - y1) / 72;
  const rows: [string, string][] = [
    [t('File name'), fileName],
    [t('File size'), fmtBytes(fileSize)],
    [t('Title'), String(i['Title'] ?? '')],
    [t('Author'), String(i['Author'] ?? '')],
    [t('Subject'), String(i['Subject'] ?? '')],
    [t('Keywords'), String(i['Keywords'] ?? '')],
    [t('Created'), fmtDate(i['CreationDate'])],
    [t('Modified'), fmtDate(i['ModDate'])],
    [t('Application'), String(i['Creator'] ?? '')],
    [t('PDF producer'), String(i['Producer'] ?? '')],
    [t('PDF version'), String(i['PDFFormatVersion'] ?? '')],
    [t('Page count'), String(doc.numPages)],
    [t('Page size'), `${(wIn * 25.4).toFixed(0)} × ${(hIn * 25.4).toFixed(0)} mm (${wIn.toFixed(2)} × ${hIn.toFixed(2)} in)`],
    [t('Fast web view'), i['IsLinearized'] ? t('Yes') : t('No')],
  ];
  const table = h('table', { class: 'snx-pdf-props' });
  for (const [k, v] of rows) table.append(h('tr', {}, h('th', {}, k), h('td', {}, v || '—')));
  const btn = h('button', { type: 'button', class: 'snx-pdf-btn primary', 'data-testid': 'pdf-properties-close', onclick: () => m.close() }, t('Close'));
  const m = modal(host, 'pdf-properties', t('Document properties'), [table, h('div', { class: 'snx-pdf-dialog-buttons' }, btn)], () => undefined);
  btn.focus();
}
