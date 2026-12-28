import type { DocKind, EditorMode, OfficeEditor } from '../core/types';
import { openDocument } from './open';

/**
 * <snx-office src="..." file-name="report.xlsx" mode="view|edit"></snx-office>
 * or set `.data = ArrayBuffer` from code. Re-dispatches editor events as DOM CustomEvents
 * (snx-ready, snx-change, snx-save, snx-error, snx-page, snx-refused).
 */
export class SnxOfficeElement extends HTMLElement {
  static observedAttributes = ['src', 'mode', 'file-name', 'kind'];
  editor: OfficeEditor | null = null;
  private loadSeq = 0;
  private _data: ArrayBuffer | Uint8Array | null = null;
  /** Called with English text; hosts plug in their translation here. */
  t: (s: string) => string = (s) => s;
  author = '';
  /** Set before the file is given: every edit in a Word file is a tracked change by `author`. */
  track = false;
  /** Set before the file is given: the host has its own toolbar. */
  hideToolbar = false;

  set data(v: ArrayBuffer | Uint8Array | null) {
    this._data = v;
    if (v) void this.open(v);
  }
  get data(): ArrayBuffer | Uint8Array | null {
    return this._data;
  }

  connectedCallback(): void {
    this.style.display ||= 'block';
    const src = this.getAttribute('src');
    if (src && !this.editor) void this.fetchAndOpen(src);
  }

  disconnectedCallback(): void {
    this.editor?.destroy();
    this.editor = null;
  }

  attributeChangedCallback(name: string, old: string | null, value: string | null): void {
    if (old === value || !this.isConnected) return;
    if (name === 'src' && value) void this.fetchAndOpen(value);
    if (name === 'mode' && this.editor) {
      this.editor.setMode((value as EditorMode) || 'edit');
      this.dataset['mode'] = value || 'edit';
    }
  }

  async save(): Promise<Uint8Array | null> {
    return this.editor ? this.editor.save() : null;
  }

  private async fetchAndOpen(src: string): Promise<void> {
    try {
      const resp = await fetch(src);
      if (!resp.ok) throw new Error(`Could not download the file (${resp.status})`);
      await this.open(await resp.arrayBuffer());
    } catch (cause) {
      this.fail(cause);
    }
  }

  private async open(data: ArrayBuffer | Uint8Array): Promise<void> {
    const seq = ++this.loadSeq;
    this.editor?.destroy();
    this.editor = null;
    this.replaceChildren();
    try {
      const fileName = this.getAttribute('file-name') ?? this.getAttribute('src')?.split('?')[0].split('/').pop() ?? undefined;
      const editor = await openDocument(this, data, {
        fileName,
        kind: (this.getAttribute('kind') as DocKind) || undefined,
        mode: (this.getAttribute('mode') as EditorMode) || 'edit',
        t: this.t,
        author: this.author,
        track: this.track,
        hideToolbar: this.hideToolbar,
      });
      if (seq !== this.loadSeq) return editor.destroy();
      this.editor = editor;
      for (const name of ['change', 'save', 'error', 'page', 'refused'] as const) {
        editor.on(name, (detail) => this.dispatchEvent(new CustomEvent('snx-' + name, { detail })));
      }
      this.dispatchEvent(new CustomEvent('snx-ready', { detail: { kind: editor.kind } }));
    } catch (cause) {
      if (seq === this.loadSeq) this.fail(cause);
    }
  }

  private fail(cause: unknown): void {
    const message = cause instanceof Error ? cause.message : String(cause);
    this.replaceChildren(Object.assign(document.createElement('div'), { className: 'snx-error', textContent: this.t('This file could not be opened.') + ' ' + message }));
    this.dispatchEvent(new CustomEvent('snx-error', { detail: { message, cause } }));
  }
}

export function defineSnxOffice(tag = 'snx-office'): void {
  if (!customElements.get(tag)) customElements.define(tag, SnxOfficeElement);
}
