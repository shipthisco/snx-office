/**
 * sharedStrings.xml read/write. Reading uses a hand-written scanner (files can hold 100k+ strings);
 * rich entries (<r> runs) keep their runs, phonetic runs (<rPh>) are ignored.
 */
import type { RichRun } from '../model/types';
import type { StringTable } from '../model/strings';
import { decodeEntities, decodeOoxmlEscapes, encodeOoxmlEscapes, escapeText, parseTree, kids, kid } from './xmlTree';
import { parseFont } from './stylesReader';
import { fontInner } from './stylesWriter';

/** Concatenate the text of <t> elements in src[from, to), skipping <rPh> phonetic runs. */
export function collectText(src: string, from: number, to: number): string {
  let out = '';
  let i = from;
  for (;;) {
    const lt = src.indexOf('<', i);
    if (lt < 0 || lt >= to) break;
    // <t>, <t xml:space=..>, <x:t> ... ; skip <rPh>...</rPh>
    const c1 = src.charCodeAt(lt + 1);
    if (c1 === 47) {
      i = lt + 2;
      continue;
    }
    let ne = lt + 1;
    while (ne < to) {
      const ch = src.charCodeAt(ne);
      if (ch === 32 || ch === 62 || ch === 47 || ch === 9 || ch === 10 || ch === 13) break;
      ne++;
    }
    let name = src.slice(lt + 1, ne);
    const colon = name.indexOf(':');
    if (colon >= 0) name = name.slice(colon + 1);
    const gt = src.indexOf('>', ne);
    if (name === 'rPh') {
      const end = src.indexOf('rPh>', gt);
      i = end < 0 ? to : end + 4;
      continue;
    }
    if (name === 't' && src.charCodeAt(gt - 1) !== 47) {
      const close = src.indexOf('</', gt + 1);
      out += src.slice(gt + 1, close);
      i = close;
      continue;
    }
    i = gt + 1;
  }
  return decodeOoxmlEscapes(decodeEntities(out));
}

/** Parse rich runs of an <si>/<is> element source. */
export function parseRuns(xml: string): RichRun[] | undefined {
  const root = parseTree(xml).children[0];
  const rs = kids(root, 'r');
  if (!rs.length) return undefined;
  return rs.map((r) => {
    const t = kid(r, 't');
    const run: RichRun = { text: decodeOoxmlEscapes(t?.text ?? '') };
    const pr = kid(r, 'rPr');
    if (pr) run.font = parseFont(pr);
    return run;
  });
}

/** Fill `table` with the entries of sharedStrings.xml, positionally (id = index). */
export function readSharedStrings(src: string, table: StringTable): void {
  let i = 0;
  for (;;) {
    const si = findOpen(src, 'si', i);
    if (si < 0) break;
    const gt = src.indexOf('>', si);
    if (src.charCodeAt(gt - 1) === 47) {
      table.push('');
      i = gt + 1;
      continue;
    }
    const end = findClose(src, 'si', gt);
    const inner0 = gt + 1;
    // Rich entry if an <r> or <x:r> element follows somewhere inside.
    const rich = hasRun(src, inner0, end);
    if (rich) {
      const runs = parseRuns(src.slice(si, src.indexOf('>', end) + 1));
      if (runs) table.push(runs.map((r) => r.text).join(''), runs);
      else table.push(collectText(src, inner0, end));
    } else {
      table.push(collectText(src, inner0, end));
    }
    i = end + 1;
  }
}

const RUN_RE = /<(?:\w+:)?r[\s>]/;

function hasRun(src: string, from: number, to: number): boolean {
  return RUN_RE.test(src.slice(from, to));
}

/** Index of `<name` or `<p:name` followed by space, '>' or '/'. */
function findOpen(src: string, name: string, from: number): number {
  let i = from;
  for (;;) {
    const lt = src.indexOf('<', i);
    if (lt < 0) return -1;
    let j = lt + 1;
    if (src.charCodeAt(j) === 47 || src.charCodeAt(j) === 63 || src.charCodeAt(j) === 33) {
      i = j;
      continue;
    }
    let k = j;
    while (k < src.length) {
      const ch = src.charCodeAt(k);
      if (ch === 32 || ch === 62 || ch === 47 || ch === 58) break;
      k++;
    }
    if (src.charCodeAt(k) === 58) {
      j = k + 1;
      k = j;
      while (k < src.length) {
        const ch = src.charCodeAt(k);
        if (ch === 32 || ch === 62 || ch === 47) break;
        k++;
      }
    }
    if (k - j === name.length && src.startsWith(name, j)) return lt;
    i = lt + 1;
  }
}

/** Index of the '<' of `</name>` / `</p:name>` after `from`. */
function findClose(src: string, name: string, from: number): number {
  let i = from;
  for (;;) {
    const lt = src.indexOf('</', i);
    if (lt < 0) return src.length;
    const gt = src.indexOf('>', lt);
    let n = src.slice(lt + 2, gt).trim();
    const colon = n.indexOf(':');
    if (colon >= 0) n = n.slice(colon + 1);
    if (n === name) return lt;
    i = gt + 1;
  }
}

/** <t> element with xml:space when needed. */
export function tXml(text: string): string {
  const enc = escapeText(encodeOoxmlEscapes(text));
  const preserve = /^\s|\s$|\n/.test(text);
  return preserve ? `<t xml:space="preserve">${enc}</t>` : `<t>${enc}</t>`;
}

export function runsXml(runs: RichRun[]): string {
  let s = '';
  for (const r of runs) s += '<r>' + (r.font ? `<rPr>${fontInner(r.font, true)}</rPr>` : '') + tXml(r.text) + '</r>';
  return s;
}

/** Serialise the whole table. `count` = number of cell references (optional, informational). */
export function writeSharedStrings(table: StringTable, count?: number): string {
  const parts: string[] = [];
  table.forEach((text, runs) => {
    parts.push(runs ? `<si>${runsXml(runs)}</si>` : `<si>${tXml(text)}</si>`);
  });
  const cnt = count !== undefined ? ` count="${count}"` : '';
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"${cnt} uniqueCount="${table.size}">` +
    parts.join('') +
    '</sst>'
  );
}
