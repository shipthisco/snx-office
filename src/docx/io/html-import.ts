/**
 * Clean HTML → model blocks, for paste. Handles plain HTML, Word's clipboard HTML (mso-* styles, <o:p>, list
 * paragraphs with mso-list) and Google Docs (the docs-internal-guid <b style="font-weight:normal"> wrapper).
 * The returned blocks are detached (new ids); insert them with insertBlocksAt.
 */
import type { Block, DocxDocument, Inline, ParaProps, Paragraph, RunProps, Table, TableCell, TableRow } from '../model/types';
import { newId, pageGeometry } from '../model/document';
import { ensureList } from '../model/numbering';
import { normalizeInlines } from '../model/inlines';
import { addMedia } from '../model/edit';
import { pxToEmu } from '../model/units';

const BLOCK = new Set(['P', 'DIV', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'LI', 'BLOCKQUOTE', 'PRE', 'ADDRESS', 'SECTION', 'ARTICLE',
  'HEADER', 'FOOTER', 'MAIN', 'NAV', 'ASIDE', 'FIGURE', 'FIGCAPTION', 'DT', 'DD', 'DL', 'CENTER']);
const SKIP = new Set(['SCRIPT', 'STYLE', 'HEAD', 'TITLE', 'META', 'LINK', 'NOSCRIPT', 'TEMPLATE', 'XML']);

const NAMED: Record<string, string> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080',
  orange: 'FFA500', purple: '800080', navy: '000080', teal: '008080', maroon: '800000', silver: 'C0C0C0', lime: '00FF00', aqua: '00FFFF',
};

export function cssColor(v: string): string | undefined {
  const s = v.trim().toLowerCase();
  if (s.startsWith('#')) {
    const h = s.slice(1);
    if (h.length === 3) return h.split('').map((c) => c + c).join('').toUpperCase();
    if (h.length === 6) return h.toUpperCase();
    return undefined;
  }
  const m = /^rgba?\(\s*(\d+)[ ,]+(\d+)[ ,]+(\d+)(?:[ ,/]+([\d.]+))?/.exec(s);
  if (m) {
    if (m[4] !== undefined && parseFloat(m[4]) === 0) return undefined;
    return [m[1], m[2], m[3]].map((x) => Math.min(255, +x).toString(16).padStart(2, '0')).join('').toUpperCase();
  }
  return NAMED[s];
}

function cssSizeToHalfPt(v: string): number | undefined {
  const m = /^([\d.]+)(pt|px)?$/.exec(v.trim());
  if (!m) return undefined;
  const n = parseFloat(m[1]);
  const pt = m[2] === 'px' ? n * 0.75 : n;
  return pt > 0 && pt < 1000 ? Math.round(pt * 2) : undefined;
}

function styleMap(el: Element): Map<string, string> {
  const m = new Map<string, string>();
  const s = el.getAttribute('style');
  if (!s) return m;
  for (const decl of s.split(';')) {
    const i = decl.indexOf(':');
    if (i > 0) m.set(decl.slice(0, i).trim().toLowerCase(), decl.slice(i + 1).trim());
  }
  return m;
}

/** Run props implied by an element (tag first, then inline CSS which overrides). */
function runPropsFor(el: Element, base: RunProps): RunProps {
  const r: RunProps = { ...base };
  switch (el.tagName) {
    case 'B':
    case 'STRONG':
      r.b = true;
      break;
    case 'I':
    case 'EM':
    case 'CITE':
    case 'DFN':
      r.i = true;
      break;
    case 'U':
    case 'INS':
      r.u = { val: 'single' };
      break;
    case 'S':
    case 'STRIKE':
    case 'DEL':
      r.strike = true;
      break;
    case 'SUP':
      r.vertAlign = 'superscript';
      break;
    case 'SUB':
      r.vertAlign = 'subscript';
      break;
    case 'CODE':
    case 'KBD':
    case 'SAMP':
    case 'TT':
      r.rFonts = { ascii: 'Courier New', hAnsi: 'Courier New' };
      break;
    case 'MARK':
      r.highlight = 'yellow';
      break;
    case 'FONT': {
      const c = el.getAttribute('color');
      const col = c ? cssColor(c) : undefined;
      if (col) r.color = { val: col };
      const face = el.getAttribute('face');
      if (face) r.rFonts = { ascii: face.split(',')[0].trim(), hAnsi: face.split(',')[0].trim() };
      break;
    }
  }
  const st = styleMap(el);
  const fw = st.get('font-weight');
  if (fw) r.b = fw === 'bold' || fw === 'bolder' || parseInt(fw, 10) >= 600;
  const fs = st.get('font-style');
  if (fs) r.i = fs === 'italic' || fs === 'oblique';
  const td = st.get('text-decoration') ?? st.get('text-decoration-line');
  if (td) {
    if (td.includes('underline')) r.u = { val: 'single' };
    else if (td.includes('none')) delete r.u;
    if (td.includes('line-through')) r.strike = true;
    else if (td.includes('none')) delete r.strike;
  }
  const color = st.get('color');
  if (color) {
    const c = cssColor(color);
    if (c && c !== '000000') r.color = { val: c };
    else if (c === '000000') delete r.color;
  }
  const bg = st.get('background-color') ?? st.get('background');
  if (bg) {
    const c = cssColor(bg);
    if (c && c !== 'FFFFFF') r.shd = { val: 'clear', color: 'auto', fill: c };
  }
  const size = st.get('font-size');
  if (size) {
    const hp = cssSizeToHalfPt(size);
    if (hp) r.sz = hp;
  }
  const ff = st.get('font-family');
  if (ff) {
    const fam = ff.split(',')[0].replace(/["']/g, '').trim();
    if (fam && !/^(inherit|initial|serif|sans-serif|monospace)$/i.test(fam)) r.rFonts = { ascii: fam, hAnsi: fam, cs: fam };
  }
  const va = st.get('vertical-align');
  if (va === 'super') r.vertAlign = 'superscript';
  else if (va === 'sub') r.vertAlign = 'subscript';
  return r;
}

interface Walker {
  doc: DocxDocument;
  out: Block[];
  cur: Paragraph | null;
  /** Hyperlink being filled, if inside <a>. */
  link: Inline[] | null;
  pre: number;
  listStack: ('bullet' | 'decimal')[];
  quote: number;
}

/** Interning so identical run props share one object. */
const propsIntern = (): ((r: RunProps) => RunProps) => {
  const m = new Map<string, RunProps>();
  return (r) => {
    const k = JSON.stringify(r);
    let x = m.get(k);
    if (!x) m.set(k, (x = r));
    return x;
  };
};

export function htmlToBlocks(doc: DocxDocument, html: string): Block[] {
  const parsed = new DOMParser().parseFromString(html, 'text/html');
  const w: Walker = { doc, out: [], cur: null, link: null, pre: 0, listStack: [], quote: 0 };
  const intern = propsIntern();
  walkChildren(w, parsed.body, {}, intern);
  flush(w);
  for (const b of w.out) if (b.type === 'p') b.inlines = normalizeInlines(b.inlines);
  return w.out;
}

function flush(w: Walker): void {
  if (w.cur) {
    w.out.push(w.cur);
    w.cur = null;
  }
}

function ensurePara(w: Walker, props: ParaProps = {}): Paragraph {
  if (!w.cur) w.cur = { type: 'p', id: newId('p'), props, inlines: [], rev: 0 };
  return w.cur;
}

function pushInline(w: Walker, i: Inline): void {
  if (w.link) w.link.push(i);
  else ensurePara(w).inlines.push(i);
}

function paraPropsFor(w: Walker, el: Element): ParaProps {
  const p: ParaProps = {};
  const styles = w.doc.styles.styles;
  const tag = el.tagName;
  if (/^H[1-6]$/.test(tag) && styles.has('Heading' + tag[1])) p.styleId = 'Heading' + tag[1];
  if ((tag === 'BLOCKQUOTE' || w.quote) && styles.has('Quote')) p.styleId = 'Quote';
  const st = styleMap(el);
  const align = st.get('text-align') ?? el.getAttribute('align') ?? (tag === 'CENTER' ? 'center' : undefined);
  if (align === 'center' || align === 'right' || align === 'left') p.jc = align;
  else if (align === 'justify') p.jc = 'both';
  const ml = st.get('margin-left');
  if (ml && !w.listStack.length) {
    const hp = cssSizeToHalfPt(ml);
    if (hp) p.ind = { left: hp * 10 };
  }
  return p;
}

function walkChildren(w: Walker, el: Element, rp: RunProps, intern: (r: RunProps) => RunProps): void {
  for (let n = el.firstChild; n; n = n.nextSibling) walkNode(w, n, rp, intern);
}

function walkNode(w: Walker, n: Node, rp: RunProps, intern: (r: RunProps) => RunProps): void {
  if (n.nodeType === 3) {
    let t = n.nodeValue ?? '';
    if (!w.pre) {
      t = t.replace(/[ \t\n\r\f]+/g, ' ').replace(/\u00a0/g, ' ');
      if (!w.cur && !w.link && !t.trim()) return;
      if (w.cur && !w.cur.inlines.length && !w.link) t = t.replace(/^ +/, '');
      if (!t) return;
      pushInline(w, { type: 'text', props: intern(rp), text: t });
    } else {
      const lines = t.split('\n');
      lines.forEach((line, i) => {
        if (i > 0) {
          const props = w.cur?.props ?? {};
          flush(w);
          ensurePara(w, props);
        }
        const parts = line.split('\t');
        parts.forEach((part, j) => {
          if (j > 0) pushInline(w, { type: 'tab', props: intern(rp) });
          if (part) pushInline(w, { type: 'text', props: intern(rp), text: part });
        });
      });
    }
    return;
  }
  if (n.nodeType !== 1) return;
  const el = n as Element;
  const tag = el.tagName.toUpperCase();
  if (SKIP.has(tag) || tag.includes(':') && tag !== 'O:P') return;
  const st = styleMap(el);
  if ((st.get('mso-list') ?? '').toLowerCase() === 'ignore' || st.get('display') === 'none') return;
  if (tag === 'O:P') return walkChildren(w, el, rp, intern);
  if (tag === 'BR') {
    if (w.cur || w.link) pushInline(w, { type: 'break', props: intern(rp), kind: 'line' });
    else ensurePara(w);
    return;
  }
  if (tag === 'HR') {
    flush(w);
    w.out.push({ type: 'p', id: newId('p'), props: { borders: { bottom: { val: 'single', sz: 6, space: 1, color: 'auto' } } }, inlines: [], rev: 0 });
    return;
  }
  if (tag === 'IMG') return image(w, el, rp, intern);
  if (tag === 'TABLE') {
    flush(w);
    const t = table(w, el, rp, intern);
    if (t) w.out.push(t);
    return;
  }
  if (tag === 'UL' || tag === 'OL') {
    flush(w);
    w.listStack.push(tag === 'UL' ? 'bullet' : 'decimal');
    walkChildren(w, el, rp, intern);
    w.listStack.pop();
    flush(w);
    return;
  }
  if (tag === 'A') {
    const href = el.getAttribute('href');
    if (!href || w.link) return walkChildren(w, el, runPropsFor(el, rp), intern);
    const children: Inline[] = [];
    w.link = children;
    const linkProps = runPropsFor(el, { ...rp, ...(w.doc.styles.styles.has('Hyperlink') ? { rStyle: 'Hyperlink' } : {}) });
    walkChildren(w, el, linkProps, intern);
    w.link = null;
    if (children.length) {
      pushInline(w, href.startsWith('#') ? { type: 'hyperlink', anchor: href.slice(1), children } : { type: 'hyperlink', url: href, children });
    }
    return;
  }
  if (BLOCK.has(tag)) {
    flush(w);
    const props = paraPropsFor(w, el);
    const mso = (st.get('mso-list') ?? '').toLowerCase();
    if (tag === 'LI' || /l\d+\s+level\d+/.test(mso)) {
      let kind = w.listStack[w.listStack.length - 1] ?? 'bullet';
      let ilvl = Math.max(0, w.listStack.length - 1);
      if (mso) {
        const lvl = /level(\d+)/.exec(mso);
        ilvl = lvl ? Math.max(0, parseInt(lvl[1], 10) - 1) : 0;
        const label = el.querySelector('[style*="mso-list"]')?.textContent?.trim() ?? '';
        kind = /^[\w]{1,4}[.)]/.test(label) ? 'decimal' : 'bullet';
      }
      props.numPr = { numId: ensureList(w.doc.numbering, kind), ilvl: Math.min(8, ilvl) };
      if (!props.styleId && w.doc.styles.styles.has('ListParagraph')) props.styleId = 'ListParagraph';
    }
    if (tag === 'PRE') w.pre++;
    if (tag === 'BLOCKQUOTE') w.quote++;
    ensurePara(w, props);
    const prp = tag === 'PRE' ? { ...rp, rFonts: { ascii: 'Courier New', hAnsi: 'Courier New' } } : rp;
    walkChildren(w, el, runPropsFor(el, prp), intern);
    if (tag === 'PRE') w.pre--;
    if (tag === 'BLOCKQUOTE') w.quote--;
    flush(w);
    return;
  }
  walkChildren(w, el, runPropsFor(el, rp), intern);
}

function image(w: Walker, el: Element, rp: RunProps, intern: (r: RunProps) => RunProps): void {
  const src = el.getAttribute('src') ?? '';
  const m = /^data:(image\/[\w+.-]+);base64,(.*)$/s.exec(src);
  if (!m) {
    const alt = el.getAttribute('alt');
    if (alt) pushInline(w, { type: 'text', props: intern(rp), text: alt });
    return;
  }
  const bin = atob(m[2].replace(/\s+/g, ''));
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  const wPx = parseFloat(el.getAttribute('width') ?? '') || 200;
  const hPx = parseFloat(el.getAttribute('height') ?? '') || wPx * 0.75;
  pushInline(w, {
    type: 'image',
    props: intern(rp),
    target: addMedia(w.doc, bytes, m[1]),
    cx: pxToEmu(wPx),
    cy: pxToEmu(hPx),
    anchor: false,
    descr: el.getAttribute('alt') ?? undefined,
  });
}

function table(w: Walker, el: Element, rp: RunProps, intern: (r: RunProps) => RunProps): Table | null {
  const trs = Array.from(el.querySelectorAll('tr')).filter((tr) => tr.closest('table') === el);
  if (!trs.length) return null;
  // grid: account for colspan and rowspan carry-over
  const carry: number[] = [];
  const rows: TableRow[] = [];
  let cols = 0;
  for (const tr of trs) {
    const row: TableRow = { id: newId('r'), props: {}, cells: [] };
    let g = 0;
    const take = (): void => {
      while (carry[g] > 0) {
        carry[g]--;
        row.cells.push({ id: newId('c'), props: { vMerge: 'continue' }, blocks: [{ type: 'p', id: newId('p'), props: {}, inlines: [], rev: 0 }] });
        g++;
      }
    };
    for (const td of Array.from(tr.children).filter((c) => c.tagName === 'TD' || c.tagName === 'TH')) {
      take();
      const span = Math.max(1, parseInt(td.getAttribute('colspan') ?? '1', 10) || 1);
      const rowspan = Math.max(1, parseInt(td.getAttribute('rowspan') ?? '1', 10) || 1);
      const sub: Walker = { ...w, out: [], cur: null, link: null, listStack: [] };
      walkChildren(sub, td, runPropsFor(td, td.tagName === 'TH' ? { ...rp, b: true } : rp), intern);
      flush(sub);
      const cell: TableCell = { id: newId('c'), props: {}, blocks: sub.out.length ? sub.out : [{ type: 'p', id: newId('p'), props: {}, inlines: [], rev: 0 }] };
      if (span > 1) cell.props.gridSpan = span;
      if (rowspan > 1) {
        cell.props.vMerge = 'restart';
        for (let k = 0; k < span; k++) carry[g + k] = Math.max(carry[g + k] ?? 0, rowspan - 1);
      }
      const bg = cssColor(styleMap(td).get('background-color') ?? td.getAttribute('bgcolor') ?? '');
      if (bg && bg !== 'FFFFFF') cell.props.shd = { val: 'clear', color: 'auto', fill: bg };
      row.cells.push(cell);
      g += span;
    }
    take();
    cols = Math.max(cols, g);
    rows.push(row);
  }
  if (!cols) return null;
  const geo = pageGeometry(w.doc.finalSection);
  const colW = Math.floor((geo.width - geo.left - geo.right) / cols);
  for (const r of rows) for (const c of r.cells) c.props.w = { w: colW * (c.props.gridSpan ?? 1), type: 'dxa' };
  const style = w.doc.styles.styles.has('TableGrid') ? 'TableGrid' : undefined;
  const b = { val: 'single', sz: 4, space: 0, color: 'auto' };
  return {
    type: 'tbl',
    id: newId('t'),
    props: style ? { style, w: { w: 0, type: 'auto' } } : { w: { w: 0, type: 'auto' }, borders: { top: b, left: b, bottom: b, right: b, insideH: b, insideV: b } },
    grid: new Array<number>(cols).fill(colW),
    rows,
    rev: 0,
  };
}

/** Plain text → paragraphs (lines) with tabs. */
export function textToBlocks(text: string, props: RunProps = {}): Paragraph[] {
  return text.replace(/\r\n?/g, '\n').split('\n').map((line) => {
    const inlines: Inline[] = [];
    line.split('\t').forEach((part, i) => {
      if (i > 0) inlines.push({ type: 'tab', props });
      if (part) inlines.push({ type: 'text', props, text: part });
    });
    return { type: 'p', id: newId('p'), props: {}, inlines, rev: 0 };
  });
}
