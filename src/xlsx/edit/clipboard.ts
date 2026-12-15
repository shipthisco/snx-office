/**
 * Clipboard formats (pure, DOM only for HTML parsing): write a range as TSV + HTML table (with inline
 * styles so Word/Sheets/Excel keep the look), read TSV (quoted fields, embedded newlines) and HTML
 * tables from Excel / Google Sheets / web pages (colspan/rowspan, x:num, mso-number-format, basic
 * font/fill/alignment styles). The internal payload (formulas, exact styles) is kept in memory and
 * matched by a token embedded in the HTML.
 */
import { MAX_COL, MAX_ROW, type Range, type Sheet } from '../model';
import { colToLetters } from '../../formula/refs';
import type { CellSnapshot } from './snapshot';

export interface ClipStyle {
  b?: boolean;
  i?: boolean;
  u?: boolean;
  strike?: boolean;
  color?: string;
  bg?: string;
  align?: 'left' | 'center' | 'right';
  valign?: 'top' | 'center' | 'bottom';
  numFmt?: string;
  fontSize?: number;
  fontFamily?: string;
  wrap?: boolean;
}

export interface ClipCell {
  text: string;
  /** Exact number from x:num (Excel) when present. */
  num?: number;
  /** Formula in R1C1 notation (Google Sheets data-sheets-formula), relative to the pasted cell. */
  formulaR1C1?: string;
  style?: ClipStyle;
}

export interface ClipGrid {
  rows: ClipCell[][];
  /** Merges relative to the top-left of the grid. */
  merges: Range[];
}

/** What we copied, kept in memory for a lossless paste inside the editor. */
export interface InternalClip {
  token: string;
  sheet: Sheet;
  range: Range;
  snap: CellSnapshot;
  merges: Range[];
  cut: boolean;
  /** Sheet version when copied (a cut is void once the source changed). */
  version: number;
}

// ----- TSV -----------------------------------------------------------------------------------

function tsvField(s: string): string {
  return /[\t\n\r"]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

/** Rows of display text -> TSV (Excel's format: CRLF-free, quoted when needed). */
export function toTsv(rows: string[][]): string {
  return rows.map((r) => r.map(tsvField).join('\t')).join('\n') + '\n';
}

/** Parse TSV text (from Excel, Sheets or a text editor) into rows of cells. */
export function parseTsv(text: string): string[][] {
  const s = text.replace(/\r\n?/g, '\n');
  const rows: string[][] = [];
  let row: string[] = [];
  let i = 0;
  const n = s.length;
  while (i <= n) {
    let field = '';
    if (s[i] === '"') {
      // Quoted field: "" is a quote; ends at a quote followed by tab/newline/end.
      let j = i + 1;
      let ok = false;
      let buf = '';
      while (j < n) {
        if (s[j] === '"') {
          if (s[j + 1] === '"') {
            buf += '"';
            j += 2;
            continue;
          }
          if (j + 1 >= n || s[j + 1] === '\t' || s[j + 1] === '\n') {
            ok = true;
            j++;
            break;
          }
          break;
        }
        buf += s[j];
        j++;
      }
      if (ok) {
        field = buf;
        i = j;
      } else {
        const end = nextSep(s, i);
        field = s.slice(i, end);
        i = end;
      }
    } else {
      const end = nextSep(s, i);
      field = s.slice(i, end);
      i = end;
    }
    row.push(field);
    if (i >= n) {
      rows.push(row);
      break;
    }
    if (s[i] === '\t') i++;
    else {
      rows.push(row);
      row = [];
      i++;
      if (i >= n) break;
    }
  }
  // A trailing newline does not make an empty last row.
  while (rows.length > 1 && rows[rows.length - 1]!.length === 1 && rows[rows.length - 1]![0] === '') rows.pop();
  return rows;
}

function nextSep(s: string, from: number): number {
  for (let k = from; k < s.length; k++) if (s[k] === '\t' || s[k] === '\n') return k;
  return s.length;
}

// ----- HTML out ------------------------------------------------------------------------------

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

export interface HtmlCellOut {
  text: string;
  style: string;
  num?: number;
  colspan?: number;
  rowspan?: number;
  /** Covered by a merge: not emitted. */
  skip?: boolean;
}

/** An HTML table for the clipboard; `token` lets our own paste find the internal payload. */
export function toHtml(rows: HtmlCellOut[][], token: string, colWidths: number[] = []): string {
  let h = `<table data-snx-clip="${esc(token)}" style="border-collapse:collapse">`;
  if (colWidths.length) h += '<colgroup>' + colWidths.map((w) => `<col style="width:${Math.round(w)}px">`).join('') + '</colgroup>';
  for (const r of rows) {
    h += '<tr>';
    for (const c of r) {
      if (c.skip) continue;
      const span = (c.colspan && c.colspan > 1 ? ` colspan="${c.colspan}"` : '') + (c.rowspan && c.rowspan > 1 ? ` rowspan="${c.rowspan}"` : '');
      const num = c.num !== undefined ? ` x:num="${c.num}"` : '';
      h += `<td${span}${num}${c.style ? ` style="${esc(c.style)}"` : ''}>${esc(c.text).replace(/\n/g, '<br>')}</td>`;
    }
    h += '</tr>';
  }
  return '<html><body><!--StartFragment-->' + h + '</table><!--EndFragment--></body></html>';
}

// ----- HTML in -------------------------------------------------------------------------------

/** Token of our own clipboard HTML, if present. */
export function clipToken(html: string): string | null {
  const m = /data-snx-clip="([^"]+)"/.exec(html);
  return m ? m[1]! : null;
}

/** Parse the first table of clipboard HTML. null when there is no table. */
export function parseHtmlTable(html: string): ClipGrid | null {
  const doc = new DOMParser().parseFromString(html, 'text/html');
  const table = doc.querySelector('table');
  if (!table) return null;
  const classStyles = readClassStyles(doc);
  const rows: ClipCell[][] = [];
  const merges: Range[] = [];
  const taken: boolean[][] = [];
  const trs = Array.from(table.querySelectorAll('tr')).filter((tr) => tr.closest('table') === table);
  trs.forEach((tr, r) => {
    rows[r] ??= [];
    taken[r] ??= [];
    let c = 0;
    for (const td of Array.from(tr.children)) {
      if (td.tagName !== 'TD' && td.tagName !== 'TH') continue;
      while (taken[r]![c]) c++;
      const cs = Math.max(1, Math.min(1000, parseInt(td.getAttribute('colspan') ?? '1', 10) || 1));
      const rs = Math.max(1, Math.min(10000, parseInt(td.getAttribute('rowspan') ?? '1', 10) || 1));
      const cell: ClipCell = { text: cellText(td) };
      const num = td.getAttribute('x:num') ?? td.getAttribute('data-sheets-value');
      if (num !== null) {
        const n = parseSheetsNum(num);
        if (n !== null) cell.num = n;
      }
      let style = readStyle(td as HTMLElement, classStyles, tr as HTMLElement);
      const sheetsFmt = parseSheetsFormat(td.getAttribute('data-sheets-numberformat'));
      if (sheetsFmt) style = { ...style, numFmt: sheetsFmt };
      if (style) cell.style = style;
      const formula = td.getAttribute('data-sheets-formula');
      if (formula && formula.startsWith('=')) cell.formulaR1C1 = formula.slice(1);
      rows[r]![c] = cell;
      for (let dr = 0; dr < rs; dr++) {
        taken[r + dr] ??= [];
        for (let dc = 0; dc < cs; dc++) taken[r + dr]![c + dc] = true;
      }
      if (cs > 1 || rs > 1) merges.push({ r1: r, c1: c, r2: r + rs - 1, c2: c + cs - 1 });
      c += cs;
    }
  });
  const width = Math.max(0, ...rows.map((r) => r.length));
  for (let r = 0; r < Math.max(rows.length, taken.length); r++) {
    rows[r] ??= [];
    for (let c = 0; c < width; c++) rows[r]![c] ??= { text: '' };
  }
  return { rows, merges };
}

/** Google Sheets puts {"1":3,"3":42} in data-sheets-value; Excel puts a plain number in x:num. */
function parseSheetsNum(s: string): number | null {
  const t = s.trim();
  if (t === '') return null;
  if (t.startsWith('{')) {
    try {
      const o = JSON.parse(t) as Record<string, unknown>;
      return o['1'] === 3 && typeof o['3'] === 'number' ? (o['3'] as number) : null;
    } catch {
      return null;
    }
  }
  const n = Number(t);
  return Number.isFinite(n) ? n : null;
}

/** Google Sheets number format kinds (data-sheets-numberformat "1") without an explicit pattern. */
const SHEETS_DEFAULT_FMT: Record<number, string> = {
  3: '0.00%',
  4: '"$"#,##0.00',
  5: 'm/d/yyyy',
  6: 'h:mm:ss AM/PM',
  7: 'm/d/yyyy h:mm:ss',
  8: '0.00E+00',
};

/** Google Sheets puts {"1":4,"2":"\"$\"#,##0.00","3":1} in data-sheets-numberformat. */
function parseSheetsFormat(s: string | null): string | undefined {
  if (!s || !s.trim().startsWith('{')) return undefined;
  try {
    const o = JSON.parse(s) as Record<string, unknown>;
    if (typeof o['2'] === 'string' && o['2'] !== '') return o['2'];
    return typeof o['1'] === 'number' ? SHEETS_DEFAULT_FMT[o['1']] : undefined;
  } catch {
    return undefined;
  }
}

const R1C1 = /R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?(?![A-Za-z0-9_.(!])/y;

/**
 * Convert an R1C1 formula (Google Sheets clipboard: =R[0]C[-1]*2, R2C3, RC[1]) to A1 notation for a cell at
 * (row, col). String literals and quoted sheet names are left alone. Out-of-sheet references become #REF!.
 */
export function r1c1ToA1(f: string, row: number, col: number): string {
  let out = '';
  let i = 0;
  while (i < f.length) {
    const ch = f[i]!;
    if (ch === '"' || ch === "'") {
      let j = i + 1;
      while (j < f.length) {
        if (f[j] === ch) {
          if (f[j + 1] === ch) j += 2;
          else break;
        } else j++;
      }
      out += f.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    const prev = i > 0 ? f[i - 1]! : '';
    if ((ch === 'R' || ch === 'r') && !/[A-Za-z0-9_.$]/.test(prev)) {
      R1C1.lastIndex = i;
      const m = R1C1.exec(f.toUpperCase());
      if (m) {
        const part = (p: string | undefined, base: number): { n: number; abs: boolean } =>
          p === undefined ? { n: base, abs: false } : p.startsWith('[') ? { n: base + Number(p.slice(1, -1)), abs: false } : { n: Number(p) - 1, abs: true };
        const r = part(m[1], row);
        const c = part(m[2], col);
        out += r.n < 0 || c.n < 0 || r.n > MAX_ROW || c.n > MAX_COL
          ? '#REF!'
          : (c.abs ? '$' : '') + colToLetters(c.n) + (r.abs ? '$' : '') + (r.n + 1);
        i += m[0].length;
        continue;
      }
    }
    out += ch;
    i++;
  }
  return out;
}

function cellText(td: Element): string {
  let out = '';
  const walk = (n: Node): void => {
    if (n.nodeType === 3) out += (n.nodeValue ?? '').replace(/[\r\n]+\s*/g, ' ');
    else if (n.nodeType === 1) {
      const el = n as Element;
      if (el.tagName === 'BR') out += '\n';
      else if (el.tagName === 'STYLE' || el.tagName === 'SCRIPT') return;
      else {
        const block = el.tagName === 'P' || el.tagName === 'DIV';
        if (block && out && !out.endsWith('\n')) out += '\n';
        n.childNodes.forEach(walk);
      }
    }
  };
  td.childNodes.forEach(walk);
  return out.replace(/ /g, ' ').replace(/^\n+|\n+$/g, '');
}

/** Excel's clipboard HTML styles cells through classes in a <style> block (.xl65 {...}). */
function readClassStyles(doc: Document): Map<string, string> {
  const out = new Map<string, string>();
  for (const st of Array.from(doc.querySelectorAll('style'))) {
    const text = (st.textContent ?? '').replace(/<!--|-->/g, '');
    const re = /\.([\w-]+)\s*\{([^}]*)\}/g;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text))) out.set(m[1]!, (out.get(m[1]!) ?? '') + ';' + m[2]!);
  }
  return out;
}

function parseCss(text: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const part of text.split(';')) {
    const k = part.indexOf(':');
    if (k < 0) continue;
    out.set(part.slice(0, k).trim().toLowerCase(), part.slice(k + 1).trim());
  }
  return out;
}

function readStyle(td: HTMLElement, classes: Map<string, string>, tr: HTMLElement): ClipStyle | undefined {
  let css = '';
  for (const cls of Array.from(td.classList)) css += ';' + (classes.get(cls) ?? '');
  css += ';' + (tr.getAttribute('style') ?? '') + ';' + (td.getAttribute('style') ?? '');
  // Inline <b>/<i>/<u>/<font> wrappers (web pages, Word).
  const inner = td.querySelector('b,strong,i,em,u,s,strike,font,span[style]');
  const p = parseCss(css);
  const st: ClipStyle = {};
  const weight = p.get('font-weight');
  if (weight === 'bold' || weight === 'bolder' || (weight && +weight >= 600) || td.tagName === 'TH' || (inner && /^(B|STRONG)$/.test(inner.tagName))) st.b = true;
  if (p.get('font-style') === 'italic' || (inner && /^(I|EM)$/.test(inner.tagName))) st.i = true;
  const deco = p.get('text-decoration') ?? p.get('text-decoration-line') ?? '';
  if (deco.includes('underline') || (inner && inner.tagName === 'U')) st.u = true;
  if (deco.includes('line-through') || (inner && /^(S|STRIKE)$/.test(inner.tagName))) st.strike = true;
  const color = cssColor(p.get('color') ?? (inner?.getAttribute('color') ?? undefined));
  if (color && color !== '000000') st.color = color;
  const bg = cssColor(p.get('background-color') ?? p.get('background') ?? td.getAttribute('bgcolor') ?? undefined);
  if (bg && bg !== 'FFFFFF') st.bg = bg;
  const al = (p.get('text-align') ?? td.getAttribute('align') ?? '').toLowerCase();
  if (al === 'left' || al === 'center' || al === 'right') st.align = al;
  const va = (p.get('vertical-align') ?? td.getAttribute('valign') ?? '').toLowerCase();
  if (va === 'top') st.valign = 'top';
  else if (va === 'middle') st.valign = 'center';
  const fmt = p.get('mso-number-format');
  if (fmt) st.numFmt = decodeMsoFormat(fmt);
  const size = p.get('font-size');
  if (size) {
    const m = /([\d.]+)\s*(pt|px)?/.exec(size);
    if (m) st.fontSize = Math.round((m[2] === 'px' ? (+m[1]! * 72) / 96 : +m[1]!) * 2) / 2;
  }
  const fam = p.get('font-family');
  if (fam) st.fontFamily = fam.split(',')[0]!.replace(/["']/g, '').trim();
  const ws = p.get('white-space');
  if (ws && /normal|pre-wrap/.test(ws) && p.has('mso-number-format')) st.wrap = true;
  return Object.keys(st).length ? st : undefined;
}

function decodeMsoFormat(f: string): string {
  let s = f.trim();
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) s = s.slice(1, -1);
  s = s.replace(/\\0022/g, '"').replace(/\\0027/g, "'").replace(/\\@/g, '@');
  // Excel escapes with backslashes: \#\,\#\#0\.00 -> #,##0.00 (but keep \\ and \" meaning literals).
  s = s.replace(/\\([#,.0%E+\-$:/ ()?])/g, '$1');
  if (s === '@' || s.toLowerCase() === 'general') return s === '@' ? '@' : 'General';
  return s;
}

/** CSS colour -> 'RRGGBB' (named basics, #rgb, #rrggbb, rgb()). */
export function cssColor(v: string | undefined): string | undefined {
  if (!v) return undefined;
  const s = v.trim().toLowerCase().replace(/\s*!important$/, '');
  const named: Record<string, string> = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', orange: 'FFA500', purple: '800080', navy: '000080', windowtext: '000000', window: 'FFFFFF' };
  if (named[s]) return named[s];
  let m = /^#([0-9a-f]{3})$/.exec(s);
  if (m) return m[1]!.split('').map((ch) => ch + ch).join('').toUpperCase();
  m = /^#([0-9a-f]{6})$/.exec(s);
  if (m) return m[1]!.toUpperCase();
  m = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?\s*\)$/.exec(s);
  if (m) {
    if (m[4] !== undefined && +m[4] === 0) return undefined;
    return [m[1], m[2], m[3]].map((x) => Math.min(255, +x!).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  return undefined;
}
