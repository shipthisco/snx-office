/**
 * Keep rich-text runs when a rich cell is edited as plain text in the cell editor (F2, type, Enter): the
 * edit is located with a common prefix/suffix diff, unchanged text keeps its run formatting and inserted
 * text takes the formatting of the run it was typed into (like Excel).
 */
import type { RichRun } from '../model';

/** Runs for `next` derived from `runs` (whose concatenated text is the old text). */
export function editRuns(runs: RichRun[], next: string): RichRun[] {
  const old = runs.map((r) => r.text).join('');
  if (old === next) return runs;
  let pre = 0;
  const max = Math.min(old.length, next.length);
  while (pre < max && old.charCodeAt(pre) === next.charCodeAt(pre)) pre++;
  let suf = 0;
  while (suf < max - pre && old.charCodeAt(old.length - 1 - suf) === next.charCodeAt(next.length - 1 - suf)) suf++;
  const inserted = next.slice(pre, next.length - suf);
  const delEnd = old.length - suf;
  // the run that receives inserted text: the one containing the character before the edit point
  const at = pre > 0 ? pre - 1 : 0;
  const out: RichRun[] = [];
  let pos = 0;
  let placed = inserted === '';
  for (const r of runs) {
    const start = pos;
    const end = pos + r.text.length;
    pos = end;
    // keep [start, pre) and [delEnd, end) of this run
    let text = '';
    if (start < pre) text += r.text.slice(0, Math.min(end, pre) - start);
    if (!placed && at >= start && at < end) {
      text += inserted;
      placed = true;
    }
    if (end > delEnd) text += r.text.slice(Math.max(start, delEnd) - start);
    if (text) out.push(r.font ? { text, font: r.font } : { text });
  }
  if (!placed) {
    const last = runs[runs.length - 1];
    out.push(last?.font ? { text: inserted, font: last.font } : { text: inserted });
  }
  // merge neighbours that ended up with the same font object
  const merged: RichRun[] = [];
  for (const r of out) {
    const p = merged[merged.length - 1];
    if (p && p.font === r.font) merged[merged.length - 1] = { ...p, text: p.text + r.text };
    else merged.push(r);
  }
  return merged;
}
