import type { EditorOptions, OfficeEditor } from '../core/types';
import { DocxViewer, injectDocxCss } from './render/viewer';
import { DocxEditor } from './editor';

/**
 * Create the DOCX editor in `host`: paginated rendering, zoom, find, print, save (DocxViewer) plus the editing layer
 * (DocxEditor: caret, selection, typing/IME, formatting toolbar, tables, clipboard, find & replace, undo/redo).
 * In mode 'view' the same editor refuses edits but still allows selection and copy.
 */
export function createDocxEditor(host: HTMLElement, options: EditorOptions): OfficeEditor {
  injectDocxCss(host.ownerDocument);
  return new DocxEditor(host, options);
}

export { DocxViewer, DocxEditor };
