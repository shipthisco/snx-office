/**
 * Second toolbar row (edit mode only): annotation tools, style, comments panel, form highlighting,
 * page operations. Hidden in view mode through the shared `.snx-edit-only` rule.
 */
import { Toolbar } from '../core/toolbar';
import { STAMP_LABELS } from './annots/model';
import type { Tool } from './annots/tools';

const svg = (d: string) => `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;

export const EDIT_ICONS: Record<string, string> = {
  highlight: svg('<path d="m9 11-6 6v3h9l3-3"/><path d="m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4"/>'),
  underline: svg('<path d="M6 4v6a6 6 0 0 0 12 0V4M4 20h16"/>'),
  strikeout: svg('<path d="M16 4H9a3 3 0 0 0-2.83 4M14 12a4 4 0 0 1 0 8H6M4 12h16"/>'),
  ink: svg('<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>'),
  freetext: svg('<path d="M4 7V4h16v3M9 20h6M12 4v16"/>'),
  note: svg('<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>'),
  rect: svg('<rect x="3" y="5" width="18" height="14" rx="1"/>'),
  ellipse: svg('<ellipse cx="12" cy="12" rx="9" ry="7"/>'),
  line: svg('<path d="M5 19 19 5"/>'),
  arrow: svg('<path d="M5 19 19 5M10 5h9v9"/>'),
  stamp: svg('<path d="M5 22h14M19.3 14H4.7a1.7 1.7 0 0 0-1.7 1.7V18h18v-2.3a1.7 1.7 0 0 0-1.7-1.7zM9 14V9a3 3 0 1 1 6 0v5"/>'),
  signature: svg('<path d="M3 17c3 0 4-10 7-10s-1 12 2 12 3-5 5-5 2 3 4 3"/><path d="M3 21h18"/>'),
  trash: svg('<path d="M3 6h18M8 6V4h8v2M6 6l1 14h10l1-14"/>'),
  undo: svg('<path d="M9 14 4 9l5-5"/><path d="M4 9h11a5 5 0 0 1 0 10h-1"/>'),
  redo: svg('<path d="m15 14 5-5-5-5"/><path d="M20 9H9a5 5 0 0 0 0 10h1"/>'),
  comments: svg('<path d="M21 11.5a8.4 8.4 0 0 1-9 8.4 8.6 8.6 0 0 1-3.8-.9L3 21l2-5.2A8.4 8.4 0 1 1 21 11.5z"/>'),
  fields: svg('<rect x="3" y="6" width="18" height="12" rx="2"/><path d="M7 12h6"/>'),
  pageRotL: svg('<rect x="7" y="7" width="10" height="14" rx="1"/><path d="M3 8a7 7 0 0 1 9-5"/><path d="M3 3v5h5"/>'),
  pageRotR: svg('<rect x="7" y="7" width="10" height="14" rx="1"/><path d="M21 8a7 7 0 0 0-9-5"/><path d="M21 3v5h-5"/>'),
  pageAdd: svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M12 11v6M9 14h6"/>'),
  pageDel: svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M9 14h6"/>'),
  extract: svg('<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M12 18v-6M9 15l3 3 3-3"/>'),
  merge: svg('<path d="M8 3v4a4 4 0 0 0 4 4h0a4 4 0 0 1 4 4v6"/><path d="M16 3v4a4 4 0 0 1-4 4"/><path d="m13 18 3 3 3-3"/>'),
  flatten: svg('<path d="m12 2 9 5-9 5-9-5 9-5z"/><path d="m3 12 9 5 9-5M3 17l9 5 9-5"/>'),
};

export interface EditActions {
  setTool(tool: Tool): void;
  setStamp(label: string): void;
  setColor(color: string): void;
  setWidth(width: number): void;
  deleteSelected(): void;
  undo(): void;
  redo(): void;
  toggleComments(): void;
  toggleFieldHighlight(): void;
  rotatePages(dir: 1 | -1): void;
  insertBlank(): void;
  deletePages(): void;
  extractPages(): void;
  mergePdf(): void;
  exportFlat(): void;
}

export const TOOL_IDS: Tool[] = ['highlight', 'underline', 'strikeout', 'ink', 'freetext', 'note', 'rect', 'ellipse', 'line', 'arrow', 'stamp', 'signature'];

const TOOL_LABEL: Record<string, string> = {
  highlight: 'Highlight text',
  underline: 'Underline text',
  strikeout: 'Strike through text',
  ink: 'Draw',
  freetext: 'Text box',
  note: 'Sticky note',
  rect: 'Rectangle',
  ellipse: 'Ellipse',
  line: 'Line',
  arrow: 'Arrow',
  stamp: 'Stamp',
  signature: 'Signature',
};

export class EditToolbar {
  readonly tb: Toolbar;

  constructor(t: (s: string) => string, a: EditActions) {
    const tb = (this.tb = new Toolbar(t));
    tb.el.classList.add('snx-edit-only', 'snx-pdf-editbar');
    tb.el.dataset['testid'] = 'pdf-edit-toolbar';
    const tool = (id: Tool) => ({ id: 'tool-' + id, label: TOOL_LABEL[id], icon: EDIT_ICONS[id], toggle: true, run: () => a.setTool(id) });
    tb.group([tool('highlight'), tool('underline'), tool('strikeout')]);
    tb.group([tool('ink'), tool('freetext'), tool('note'), tool('rect'), tool('ellipse'), tool('line'), tool('arrow')]);
    tb.group([
      tool('stamp'),
      { id: 'stampKind', label: 'Stamp text', options: STAMP_LABELS.map((s) => ({ value: s, label: s[0] + s.slice(1).toLowerCase() })), run: a.setStamp, width: 96 },
      tool('signature'),
    ]);
    tb.group([
      { id: 'color', color: true, label: 'Colour', run: a.setColor },
      {
        id: 'width',
        label: 'Line width',
        options: ['1', '2', '3', '5', '8'].map((v) => ({ value: v, label: v + ' pt' })),
        run: (v) => a.setWidth(Number(v)),
        width: 64,
      },
      { id: 'delete', label: 'Delete annotation', icon: EDIT_ICONS.trash, run: a.deleteSelected },
    ]);
    tb.group([
      { id: 'undo', label: 'Undo', icon: EDIT_ICONS.undo, run: a.undo },
      { id: 'redo', label: 'Redo', icon: EDIT_ICONS.redo, run: a.redo },
      { id: 'comments', label: 'Comments', icon: EDIT_ICONS.comments, toggle: true, run: a.toggleComments },
      { id: 'fields', label: 'Highlight form fields', icon: EDIT_ICONS.fields, toggle: true, run: a.toggleFieldHighlight },
    ]);
    tb.group([
      { id: 'pageRotL', label: 'Rotate page left', icon: EDIT_ICONS.pageRotL, run: () => a.rotatePages(-1) },
      { id: 'pageRotR', label: 'Rotate page right', icon: EDIT_ICONS.pageRotR, run: () => a.rotatePages(1) },
      { id: 'pageAdd', label: 'Insert blank page', icon: EDIT_ICONS.pageAdd, run: a.insertBlank },
      { id: 'pageDel', label: 'Delete page', icon: EDIT_ICONS.pageDel, run: a.deletePages },
      { id: 'extract', label: 'Extract pages', icon: EDIT_ICONS.extract, run: a.extractPages },
      { id: 'merge', label: 'Merge PDF', icon: EDIT_ICONS.merge, run: a.mergePdf },
      { id: 'flatten', label: 'Download flattened PDF', icon: EDIT_ICONS.flatten, run: a.exportFlat },
    ]);
    const ids: Record<string, string> = {
      stampKind: 'pdf-stamp-kind',
      color: 'pdf-annot-color',
      width: 'pdf-annot-width',
      delete: 'pdf-annot-delete-selected',
      undo: 'pdf-undo',
      redo: 'pdf-redo',
      comments: 'pdf-comments-toggle',
      fields: 'pdf-fields-highlight',
      pageRotL: 'pdf-page-rotate-left',
      pageRotR: 'pdf-page-rotate-right',
      pageAdd: 'pdf-page-insert',
      pageDel: 'pdf-page-delete',
      extract: 'pdf-page-extract',
      merge: 'pdf-merge',
      flatten: 'pdf-export-flat',
    };
    for (const id of TOOL_IDS) ids['tool-' + id] = 'pdf-tool-' + id;
    for (const [id, tid] of Object.entries(ids)) tb.get(id)?.setAttribute('data-testid', tid);
    tb.setValue('width', '2');
    tb.setValue('color', '#dc2626');
  }

  setTool(tool: Tool): void {
    for (const id of TOOL_IDS) this.tb.setActive('tool-' + id, id === tool);
  }

  setColor(c: string): void {
    this.tb.setValue('color', c);
  }

  setWidth(w: number): void {
    this.tb.setValue('width', String(w));
  }

  setHistory(canUndo: boolean, canRedo: boolean): void {
    this.tb.setDisabled('undo', !canUndo);
    this.tb.setDisabled('redo', !canRedo);
  }

  setHasSelection(on: boolean): void {
    this.tb.setDisabled('delete', !on);
  }
}
