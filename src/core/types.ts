/**
 * The contract every editor (docx, xlsx, pdf) implements. The host (<snx-office> or the
 * Shipthis Angular wrapper) talks only to this interface.
 */
export type DocKind = 'docx' | 'xlsx' | 'pdf';

export type EditorMode = 'view' | 'edit';

export interface EditorOptions {
  /** 'view' hides editing UI and refuses mutations. Default 'edit'. */
  mode?: EditorMode;
  /** File name shown in the title bar and used for downloads. */
  fileName?: string;
  /** Translate a user-facing English sentence. Default: identity. */
  t?: (english: string) => string;
  /** The host renders its own toolbar: hide the built-in one, and a Word file's ruler and status bar. */
  hideToolbar?: boolean;
  /** Author name used for comments/annotations/track changes. */
  author?: string;
  /** Word files: every edit is a tracked change by `author`; one that cannot be is refused (see `refused`). */
  track?: boolean;
}

export interface EditorEvents {
  ready: { kind: DocKind };
  change: { dirty: boolean };
  error: { message: string; cause?: unknown };
  save: { bytes: Uint8Array; mime: string; fileName: string };
  selectionchange: Record<string, unknown>;
  /** Word files: the page in view (1-based) and the number of pages: at once, and whenever one of them changes. */
  page: { page: number; pages: number };
  /** Word files with `track`: an edit was not made. `id` names the mark whose drawn change it met, if that is why. */
  refused: { id?: string };
}

export interface OfficeEditor {
  readonly kind: DocKind;
  /** Load a document. Resolves when the first screen is painted. */
  load(data: ArrayBuffer | Uint8Array): Promise<void>;
  /** Serialize the current state back to the native format. */
  save(): Promise<Uint8Array>;
  /** Export to another format where supported (e.g. 'pdf', 'csv', 'html'). */
  export?(format: string): Promise<Uint8Array | string>;
  setMode(mode: EditorMode): void;
  isDirty(): boolean;
  undo(): void;
  redo(): void;
  print(): void;
  /** Zoom as a factor; 1 = 100%. */
  setZoom(zoom: number): void;
  getZoom(): number;
  find(query: string, opts?: { caseSensitive?: boolean; wholeWord?: boolean }): number;
  /** Scroll to a 1-based page, where the format has pages (PDF, Word). */
  goToPage?(page: number): void;
  destroy(): void;
  on<K extends keyof EditorEvents>(type: K, fn: (e: EditorEvents[K]) => void): () => void;
}

export const MIME: Record<DocKind, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pdf: 'application/pdf',
};
