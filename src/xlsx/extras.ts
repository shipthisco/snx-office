/**
 * Sheet extras around the grid: conditional formatting, pictures and charts, comment / link hover cards,
 * comment editing and data-validation drop-downs. Created by the editor shell after the editing layer;
 * every part is lazy (nothing is parsed or evaluated until a sheet that has it is shown).
 */
import type { XlsxEditor } from './view/editor';
import type { MenuEntry } from './edit/menu';
import { CfLayer } from './cf/layer';
import { openCfDialog } from './cf/dialog';
import { DrawingLayer } from './drawing/layer';
import { HoverTips } from './notes/hover';
import { openCommentDialog, setComment } from './notes/comments';
import { ValidationUi } from './notes/validation';
import css from './notes/extras.css?inline';

function injectCss(doc: Document): void {
  if (doc.head.querySelector('style[data-snx-office="xlsx-extras"]')) return;
  const s = doc.createElement('style');
  s.dataset['snxOffice'] = 'xlsx-extras';
  s.textContent = css;
  doc.head.append(s);
}

const ICON = {
  cf: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.3"><rect x="2" y="2" width="12" height="12" rx="1"/><path d="M2 6.5h12M2 10.5h12M6.5 2v12"/><rect x="7.5" y="7.5" width="5.5" height="2" fill="currentColor" stroke="none"/><rect x="7.5" y="11.5" width="3" height="1.6" fill="currentColor" stroke="none"/></svg>',
  comment: '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4"><path d="M2.5 3h11v7.5H7L4 13v-2.5H2.5z"/></svg>',
};

export class XlsxExtras {
  readonly cf: CfLayer;
  readonly drawings: DrawingLayer;
  readonly hover: HoverTips;
  readonly validation: ValidationUi;

  constructor(private ed: XlsxEditor, private author: string) {
    injectCss(ed.host.ownerDocument);
    const view = ed.view;
    const wb = (): typeof ed.wb => ed.wb;
    this.cf = new CfLayer(view, wb);
    this.drawings = new DrawingLayer(view, wb);
    this.hover = new HoverTips(view, ed.t);
    this.hover.suppressed = () => ed.editing.cellEditor.active;
    this.validation = new ValidationUi(view, wb, () => ed.host, ed.t, () => ed.mode === 'edit', (row, col, text) => {
      ed.editing.ops.setEntry(row, col, text);
      view.focus();
    });
    ed.toolbar.group([
      { id: 'condFormat', label: 'Conditional formatting', icon: ICON.cf, run: () => this.openCf() },
      { id: 'comment', label: 'Insert comment', icon: ICON.comment, run: () => this.editComment() },
    ]);
    for (const id of ['condFormat', 'comment']) {
      const b = ed.toolbar.get(id);
      b?.setAttribute('data-testid', `xlsx-tb-${id}`);
      b?.classList.add('snx-edit-only');
    }
  }

  /** A workbook was loaded. */
  reset(): void {
    this.cf.reset();
    this.drawings.reset();
    this.validation.reset();
    this.hover.hide();
  }

  /** The visible sheet changed. */
  sheetShown(): void {
    this.cf.sheetShown();
    this.drawings.sheetShown();
    this.hover.hide();
  }

  /** Formula results changed (values the conditional formats and charts depend on). */
  dataChanged(): void {
    this.cf.invalidate();
    this.drawings.invalidate();
  }

  destroy(): void {
    this.drawings.destroy();
    this.hover.destroy();
    this.validation.destroy();
  }

  openCf(): void {
    const ed = this.ed;
    if (ed.mode !== 'edit') return;
    openCfDialog(ed.host, ed.t, this.cf, ed.editing.ops, ed.view.sheet, ed.view.selection.ranges, () => ed.view.focus());
  }

  editComment(): void {
    const ed = this.ed;
    if (ed.mode !== 'edit') return;
    const a = ed.view.selection.active;
    const m = ed.view.nav.mergeAt(a.row, a.col);
    openCommentDialog(ed.host, ed.t, ed.editing.ops, ed.view.sheet, m ? m.r1 : a.row, m ? m.c1 : a.col, this.author, () => ed.view.focus());
  }

  /** Extra entries for the cell context menu. */
  menuItems(row: number, col: number, edit: boolean): MenuEntry[] {
    const sheet = this.ed.view.sheet;
    const has = sheet.comments.some((c) => c.row === row && c.col === col);
    const items: MenuEntry[] = [
      { id: 'comment', label: has ? 'Edit comment…' : 'Insert comment…', disabled: !edit, run: () => this.editComment() },
    ];
    if (has) items.push({ id: 'deleteComment', label: 'Delete comment', disabled: !edit, run: () => setComment(this.ed.editing.ops, sheet, row, col, null, this.author) });
    items.push({ id: 'condFormat', label: 'Conditional formatting…', disabled: !edit, run: () => this.openCf() });
    return items;
  }
}
