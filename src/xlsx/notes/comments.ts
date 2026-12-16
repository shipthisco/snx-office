/**
 * Add / edit / delete a cell comment (Excel "note") with undo. Edits mark the sheet so the writer
 * regenerates the comments part and its VML shapes on save.
 */
import { h } from '../../core/dom';
import { cellRef, type Comment, type Sheet } from '../model';
import { dialog } from '../edit/menu';
import type { Ops } from '../edit/ops';

type T = (s: string) => string;

/** Replace the comment at (row, col): text null deletes it. Undoable. */
export function setComment(ops: Ops, sheet: Sheet, row: number, col: number, text: string | null, author: string): boolean {
  const cur = sheet.comments.find((c) => c.row === row && c.col === col);
  if (text === null && !cur) return false;
  if (cur && text !== null && cur.text === text) return false;
  const extra = {
    save: () => sheet.comments,
    load: (s: unknown) => {
      sheet.comments = s as Comment[];
      sheet.commentsEdited = true;
    },
  };
  return ops.region(sheet, [{ r1: row, c1: col, r2: row, c2: col }], { label: text === null ? 'Delete comment' : 'Comment', values: false, extra: [extra] }, () => {
    const rest = sheet.comments.filter((c) => c !== cur);
    if (text !== null) rest.push({ row, col, author: cur?.author || author, text });
    rest.sort((a, b) => a.row - b.row || a.col - b.col);
    sheet.comments = rest;
    sheet.commentsEdited = true;
  });
}

export function openCommentDialog(host: HTMLElement, t: T, ops: Ops, sheet: Sheet, row: number, col: number, author: string, done: () => void): void {
  const cur = sheet.comments.find((c) => c.row === row && c.col === col);
  const area = h('textarea', { class: 'snx-xlsx-input snx-xlsx-note-input', rows: 5, 'data-testid': 'xlsx-comment-text', 'aria-label': t('Comment') });
  area.value = cur?.text ?? '';
  const ok = h('button', { type: 'button', class: 'snx-xlsx-btn primary', 'data-testid': 'xlsx-comment-ok' }, t('Save'));
  const del = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': 'xlsx-comment-delete', disabled: !cur }, t('Delete'));
  const cancel = h('button', { type: 'button', class: 'snx-xlsx-btn', 'data-testid': 'xlsx-comment-cancel' }, t('Cancel'));
  const title = `${t(cur ? 'Edit comment' : 'New comment')} ${cellRef(row, col)}`;
  const dlg = dialog(host, title, [area], [del, cancel, ok], 'xlsx-comment-dialog');
  const close = (): void => {
    dlg.remove();
    done();
  };
  ok.addEventListener('click', () => {
    const text = area.value.replace(/\s+$/, '');
    setComment(ops, sheet, row, col, text ? text : null, author);
    close();
  });
  del.addEventListener('click', () => {
    setComment(ops, sheet, row, col, null, author);
    close();
  });
  cancel.addEventListener('click', close);
  area.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') close();
    else if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) ok.click();
  });
  area.focus();
}
