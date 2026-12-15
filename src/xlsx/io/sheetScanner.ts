/**
 * Fast scanner for <sheetData>. Works directly on the XML string with indexOf/charCodeAt — no DOM,
 * no regex, no per-cell objects — and writes straight into the sheet's packed cell store.
 * Handles implicit row/cell positions, shared strings, inline (rich) strings, str/b/e/d types,
 * shared / array / dataTable formulas, row properties and rare per-cell attributes (cm, vm, ph).
 */
import type { RowProps } from '../model/types';
import { T_BLANK, T_BOOL, T_ERR, T_NUM, T_STR } from '../model/cellStore';
import { errorIndex, type FormulaRec, type Sheet } from '../model/sheet';
import { parseRange, stripFuturePrefixes } from '../model/refs';
import { decodeEntities } from './xmlTree';
import { collectText, parseRuns } from './sharedStrings';

const enum Ch {
  LT = 60, GT = 62, SLASH = 47, EQ = 61, QUOT = 34, APOS = 39, COLON = 58, SPACE = 32,
}

function isWs(ch: number): boolean {
  return ch === 32 || ch === 9 || ch === 10 || ch === 13;
}

/** ISO 8601 date/time text -> 1900-system serial (t="d" cells). */
export function isoToSerial(text: string): number | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?/.exec(text);
  if (!m) {
    const t = /^(\d{2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?/.exec(text);
    return t ? (+t[1]! * 3600 + +t[2]! * 60 + +(t[3] ?? 0)) / 86400 : null;
  }
  const ms = Date.UTC(+m[1]!, +m[2]! - 1, +m[3]!, +(m[4] ?? 0), +(m[5] ?? 0), 0) + +(m[6] ?? 0) * 1000;
  let serial = ms / 86400000 + 25569;
  if (serial < 61) serial -= 1; // before the fictitious 1900-02-29
  return serial;
}

interface Scan {
  src: string;
  /** Position after the tag name. */
  p: number;
}

/**
 * Parse sheetData content in src[from, to) into `sheet`. The workbook's string table must already
 * contain the shared strings (ids = sst indices).
 */
export function scanSheetData(src: string, from: number, to: number, sheet: Sheet): void {
  const store = sheet.cells;
  const strings = sheet.ctx.strings;
  const groups = new Map<string, number>();
  let row = -1;
  let col = -1;
  let i = from;
  const sc: Scan = { src, p: 0 };

  while (i < to) {
    const lt = src.indexOf('<', i);
    if (lt < 0 || lt >= to) break;
    const c1 = src.charCodeAt(lt + 1);
    if (c1 === Ch.SLASH || c1 === 63 || c1 === 33) {
      i = src.indexOf('>', lt) + 1;
      continue;
    }
    // Tag name (strip prefix).
    let ne = lt + 1;
    let ns = ne;
    for (;;) {
      const ch = src.charCodeAt(ne);
      if (ch === Ch.COLON) ns = ne + 1;
      else if (isWs(ch) || ch === Ch.GT || ch === Ch.SLASH) break;
      ne++;
    }
    const nameLen = ne - ns;
    const n0 = src.charCodeAt(ns);

    if (nameLen === 3 && n0 === 114 /* r */ && src.startsWith('row', ns)) {
      // <row r=".." ...>
      let r = -1;
      let props: RowProps | null = null;
      sc.p = ne;
      for (;;) {
        const name = nextAttr(sc);
        if (name === null) break;
        const v = attrVal;
        switch (name) {
          case 'r': r = +v - 1; break;
          case 'ht': (props ??= {}).ht = +v; break;
          case 'customHeight': if (v === '1' || v === 'true') (props ??= {}).customHeight = true; break;
          case 'hidden': if (v === '1' || v === 'true') (props ??= {}).hidden = true; break;
          case 's': (props ??= {}).s = +v; break;
          case 'customFormat': if (v === '1' || v === 'true') (props ??= {}).customFormat = true; break;
          case 'outlineLevel': if (+v) (props ??= {}).outlineLevel = +v; break;
          case 'collapsed': if (v === '1' || v === 'true') (props ??= {}).collapsed = true; break;
        }
      }
      row = r >= 0 ? r : row + 1;
      col = -1;
      if (props) {
        if (props.s !== undefined && !props.customFormat) delete props.s;
        if (Object.keys(props).length) sheet.rows.replace(row, props);
      }
      i = sc.p;
      continue;
    }

    if (nameLen === 1 && n0 === 99 /* c */) {
      let ref: string | null = null;
      let s = 0;
      let t = '';
      let extra = '';
      sc.p = ne;
      for (;;) {
        const name = nextAttr(sc);
        if (name === null) break;
        const v = attrVal;
        if (name === 'r') ref = v;
        else if (name === 's') s = +v;
        else if (name === 't') t = v;
        else if (name === 'cm' || name === 'vm' || name === 'ph') extra += ` ${name}="${v}"`;
      }
      if (ref !== null) {
        const parsed = parseRefFast(ref);
        if (parsed >= 0) {
          col = parsed & 0x3fff;
          row = Math.floor(parsed / 16384);
        } else col++;
      } else col++;
      if (row < 0) row = 0;
      const tagEnd = sc.p; // index of '>' (or '/' of '/>')
      const selfClose = src.charCodeAt(tagEnd) === Ch.SLASH;
      i = selfClose ? tagEnd + 2 : tagEnd + 1;
      if (s) store.setStyle(row, col, s);
      if (extra) sheet.cellAttrs.set(row * 16384 + col, extra);
      if (selfClose) continue;

      // Children until </c>.
      let vStart = -1;
      let vEnd = -1;
      let fText: string | null = null;
      let fAttrs: Record<string, string> | null = null;
      let inline: string | null = null;
      let inlineRuns: ReturnType<typeof parseRuns> = undefined;
      for (;;) {
        const lt2 = src.indexOf('<', i);
        if (lt2 < 0) { i = to; break; }
        if (src.charCodeAt(lt2 + 1) === Ch.SLASH) {
          // closing tag; </c> ends the cell
          const gt = src.indexOf('>', lt2);
          const close = localNameAt(src, lt2 + 2, gt);
          i = gt + 1;
          if (close === 'c') break;
          continue;
        }
        let e = lt2 + 1;
        let es = e;
        for (;;) {
          const ch = src.charCodeAt(e);
          if (ch === Ch.COLON) es = e + 1;
          else if (isWs(ch) || ch === Ch.GT || ch === Ch.SLASH) break;
          e++;
        }
        const nm = src.slice(es, e);
        if (nm === 'v') {
          const gt = src.indexOf('>', e);
          if (src.charCodeAt(gt - 1) === Ch.SLASH) { i = gt + 1; continue; }
          vStart = gt + 1;
          vEnd = src.indexOf('<', vStart);
          i = vEnd;
        } else if (nm === 'f') {
          sc.p = e;
          const fa: Record<string, string> = {};
          let any = false;
          for (;;) {
            const name = nextAttr(sc);
            if (name === null) break;
            fa[name] = attrVal;
            any = true;
          }
          if (any) fAttrs = fa;
          if (src.charCodeAt(sc.p) === Ch.SLASH) {
            fText = fText ?? '';
            i = sc.p + 2;
          } else {
            const fe = src.indexOf('<', sc.p + 1);
            fText = decodeEntities(src.slice(sc.p + 1, fe));
            i = fe;
          }
        } else if (nm === 'is') {
          const gt = src.indexOf('>', e);
          const end = findCloseTag(src, 'is', gt);
          const body = src.slice(gt + 1, end);
          if (/<(?:\w+:)?r[\s>]/.test(body)) {
            inlineRuns = parseRuns('<is>' + body + '</is>');
            inline = inlineRuns ? inlineRuns.map((x) => x.text).join('') : collectText(src, gt + 1, end);
          } else inline = collectText(src, gt + 1, end);
          i = src.indexOf('>', end) + 1;
        } else {
          // unknown child (extLst): skip to its end
          const gt = src.indexOf('>', e);
          i = src.charCodeAt(gt - 1) === Ch.SLASH ? gt + 1 : src.indexOf('>', findCloseTag(src, nm, gt)) + 1;
        }
      }

      // Value
      if (inline !== null || t === 'inlineStr') {
        const id = inlineRuns ? strings.addRich(inlineRuns) : strings.intern(inline ?? '');
        store.setValue(row, col, T_STR, id);
      } else if (vStart >= 0 && vEnd > vStart) {
        const raw = src.slice(vStart, vEnd);
        switch (t) {
          case '':
          case 'n': {
            const num = +raw;
            if (num === num) store.setValue(row, col, T_NUM, num);
            break;
          }
          case 's': store.setValue(row, col, T_STR, +raw); break;
          case 'str': store.setValue(row, col, T_STR, strings.intern(decodeEntities(raw))); break;
          case 'b': store.setValue(row, col, T_BOOL, raw === '1' || raw === 'true' ? 1 : 0); break;
          case 'e': store.setValue(row, col, T_ERR, errorIndex(decodeEntities(raw))); break;
          case 'd': {
            const serial = isoToSerial(raw);
            if (serial !== null) store.setValue(row, col, T_NUM, serial);
            break;
          }
        }
      }

      // Formula
      if (fText !== null || fAttrs) {
        const ft = fAttrs?.['t'];
        const text = fText ? stripFuturePrefixes(fText) : '';
        let fid = 0;
        if (ft === 'shared' && fAttrs?.['si'] !== undefined) {
          const si = fAttrs['si'];
          const ref = fAttrs['ref'];
          const known = groups.get(si);
          if (ref && text) {
            const range = parseRange(ref) ?? { r1: row, c1: col, r2: row, c2: col };
            const gi = sheet.sharedGroups.length;
            sheet.sharedGroups.push({ row, col, text, ref: range });
            groups.set(si, gi);
            sheet.formulas.push({ text, group: gi });
            fid = sheet.formulas.length;
          } else if (known !== undefined) {
            fid = -(known + 1);
          } else if (text) {
            sheet.formulas.push({ text });
            fid = sheet.formulas.length;
          }
        } else if (text || ft) {
          const rec: FormulaRec = { text };
          if (ft === 'array' || ft === 'dataTable') {
            rec.kind = ft;
            if (fAttrs?.['ref']) rec.ref = fAttrs['ref'];
          }
          if (fAttrs) {
            const rest: Record<string, string> = {};
            let any = false;
            for (const k in fAttrs) if (k !== 't' && k !== 'ref' && k !== 'si') { rest[k] = fAttrs[k]!; any = true; }
            if (any) rec.attrs = rest;
          }
          sheet.formulas.push(rec);
          fid = sheet.formulas.length;
        }
        if (fid !== 0) store.setFormulaId(row, col, fid);
      }
      if (store.type(row, col) === 0 && (s || fText !== null)) store.setValue(row, col, T_BLANK, 0);
      continue;
    }

    // Any other element inside sheetData: skip its start tag.
    i = src.indexOf('>', ne) + 1;
  }
}

/** Value of the attribute returned by the last nextAttr() call (module scratch, avoids allocation). */
let attrVal = '';

/** Read the next attribute after sc.p; returns its local name, or null at the tag end (sc.p at '>' or '/'). */
function nextAttr(sc: Scan): string | null {
  const src = sc.src;
  let p = sc.p;
  let ch = src.charCodeAt(p);
  while (isWs(ch)) ch = src.charCodeAt(++p);
  if (ch === Ch.GT || ch === Ch.SLASH || p >= src.length) {
    sc.p = p;
    return null;
  }
  const eq = src.indexOf('=', p);
  let ns = p;
  let ne = eq;
  while (isWs(src.charCodeAt(ne - 1))) ne--;
  for (let k = p; k < ne; k++) if (src.charCodeAt(k) === Ch.COLON) ns = k + 1;
  let q = eq + 1;
  while (isWs(src.charCodeAt(q))) q++;
  const quote = src.charCodeAt(q) === Ch.APOS ? "'" : '"';
  const close = src.indexOf(quote, q + 1);
  const raw = src.slice(q + 1, close);
  attrVal = raw.indexOf('&') >= 0 ? decodeEntities(raw) : raw;
  sc.p = close + 1;
  // Namespaced attributes other than plain ones are returned with their local name.
  return src.slice(ns, ne);
}

function localNameAt(src: string, from: number, to: number): string {
  let s = from;
  for (let k = from; k < to; k++) if (src.charCodeAt(k) === Ch.COLON) s = k + 1;
  return src.slice(s, to).trim();
}

function findCloseTag(src: string, name: string, from: number): number {
  let i = from;
  for (;;) {
    const lt = src.indexOf('</', i);
    if (lt < 0) return src.length;
    const gt = src.indexOf('>', lt);
    if (localNameAt(src, lt + 2, gt) === name) return lt;
    i = gt + 1;
  }
}

/** "AB12" -> row * 16384 + col (0-based), or -1. */
function parseRefFast(ref: string): number {
  let col = 0;
  let i = 0;
  const n = ref.length;
  for (; i < n; i++) {
    const ch = ref.charCodeAt(i);
    if (ch >= 65 && ch <= 90) col = col * 26 + (ch - 64);
    else if (ch >= 97 && ch <= 122) col = col * 26 + (ch - 96);
    else if (ch !== 36) break;
  }
  let row = 0;
  for (; i < n; i++) {
    const ch = ref.charCodeAt(i);
    if (ch >= 48 && ch <= 57) row = row * 10 + (ch - 48);
    else if (ch !== 36) return -1;
  }
  if (col === 0 || row === 0) return -1;
  return (row - 1) * 16384 + (col - 1);
}
