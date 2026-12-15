/**
 * Minimal, fast XML -> element tree parser for the small/medium OOXML parts (workbook, styles, shared
 * strings, rels, comments, the non-sheetData parts of a worksheet). Not DOM-based, so it also runs in
 * Web Workers, and it records source offsets so unmodelled elements can be re-emitted verbatim.
 * Names keep their prefix in `qname`; `name` is the local name.
 */

export interface XEl {
  name: string;
  qname: string;
  attrs: Record<string, string>;
  children: XEl[];
  /** Concatenated direct text content (entities decoded). */
  text: string;
  /** Source offsets [start, end) of the whole element, for raw re-emission. */
  start: number;
  end: number;
}

const ENTITY: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

export function decodeEntities(s: string): string {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (m, e: string) => {
    if (e[0] === '#') {
      const cp = e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : m;
    }
    return ENTITY[e] ?? m;
  });
}

export function escapeText(s: string): string {
  if (!/[&<>]/.test(s)) return s;
  return s.replace(/[&<>]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : '&gt;'));
}

export function escapeAttr(s: string): string {
  if (!/[&<>"\n\r\t]/.test(s)) return s;
  return s.replace(/[&<>"\n\r\t]/g, (c) =>
    c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : c === '"' ? '&quot;' : `&#${c.charCodeAt(0)};`
  );
}

/** Decode OOXML `_xHHHH_` escapes in shared strings. */
export function decodeOoxmlEscapes(s: string): string {
  if (s.indexOf('_x') < 0) return s;
  return s.replace(/_x([0-9A-Fa-f]{4})_/g, (_m, h: string) => String.fromCharCode(parseInt(h, 16)));
}

/** Encode characters not allowed in XML (and literal `_xHHHH_` sequences) as `_xHHHH_`. */
export function encodeOoxmlEscapes(s: string): string {
  // eslint-disable-next-line no-control-regex
  if (!/[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]|_x[0-9A-Fa-f]{4}_/.test(s)) return s;
  return s
    .replace(/_(x[0-9A-Fa-f]{4}_)/g, '_x005F_$1')
    // eslint-disable-next-line no-control-regex
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F￾￿]/g, (c) => '_x' + c.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0') + '_');
}

function localName(q: string): string {
  const i = q.indexOf(':');
  return i < 0 ? q : q.slice(i + 1);
}

/** Parse attributes in src[from, to) into an object keyed by qualified name. */
export function parseAttrs(src: string, from: number, to: number): Record<string, string> {
  const attrs: Record<string, string> = {};
  let i = from;
  while (i < to) {
    let ch = src.charCodeAt(i);
    while (i < to && (ch === 32 || ch === 9 || ch === 10 || ch === 13)) ch = src.charCodeAt(++i);
    if (i >= to) break;
    const eq = src.indexOf('=', i);
    if (eq < 0 || eq >= to) break;
    const name = src.slice(i, eq).trim();
    let q = eq + 1;
    while (q < to && src.charCodeAt(q) !== 34 && src.charCodeAt(q) !== 39) q++;
    const quote = src[q]!;
    const close = src.indexOf(quote, q + 1);
    if (close < 0) break;
    attrs[name] = decodeEntities(src.slice(q + 1, close));
    i = close + 1;
  }
  return attrs;
}

/** Parse a whole XML document (or fragment with one root) into a tree. */
export function parseTree(src: string, from = 0, to = src.length): XEl {
  const root: XEl = { name: '#document', qname: '#document', attrs: {}, children: [], text: '', start: from, end: to };
  const stack: XEl[] = [root];
  let i = from;
  while (i < to) {
    const lt = src.indexOf('<', i);
    if (lt < 0 || lt >= to) {
      appendText(stack[stack.length - 1]!, src.slice(i, to));
      break;
    }
    if (lt > i) appendText(stack[stack.length - 1]!, src.slice(i, lt));
    const c1 = src.charCodeAt(lt + 1);
    if (c1 === 63 /* ? */) {
      i = src.indexOf('?>', lt) + 2;
      continue;
    }
    if (c1 === 33 /* ! */) {
      if (src.startsWith('<!--', lt)) {
        i = src.indexOf('-->', lt) + 3;
      } else if (src.startsWith('<![CDATA[', lt)) {
        const e = src.indexOf(']]>', lt);
        stack[stack.length - 1]!.text += src.slice(lt + 9, e);
        i = e + 3;
      } else {
        i = src.indexOf('>', lt) + 1;
      }
      if (i <= 2) break;
      continue;
    }
    const gt = findTagEnd(src, lt);
    if (c1 === 47 /* / */) {
      const top = stack.pop()!;
      top.end = gt + 1;
      if (stack.length === 0) break;
      i = gt + 1;
      continue;
    }
    let ne = lt + 1;
    while (ne < gt) {
      const ch = src.charCodeAt(ne);
      if (ch === 32 || ch === 47 || ch === 9 || ch === 10 || ch === 13) break;
      ne++;
    }
    const qname = src.slice(lt + 1, ne);
    const selfClose = src.charCodeAt(gt - 1) === 47;
    const el: XEl = {
      name: localName(qname),
      qname,
      attrs: parseAttrs(src, ne, selfClose ? gt - 1 : gt),
      children: [],
      text: '',
      start: lt,
      end: gt + 1,
    };
    stack[stack.length - 1]!.children.push(el);
    if (!selfClose) stack.push(el);
    i = gt + 1;
  }
  return root;
}

function appendText(el: XEl, raw: string): void {
  if (el.name === '#document') return;
  el.text += decodeEntities(raw);
}

/** Index of the '>' closing the tag that starts at `lt`, skipping quoted attribute values. */
export function findTagEnd(src: string, lt: number): number {
  let i = lt + 1;
  for (;;) {
    const gt = src.indexOf('>', i);
    if (gt < 0) return src.length - 1;
    const q1 = src.indexOf('"', i);
    const q2 = src.indexOf("'", i);
    let q = q1 < 0 ? q2 : q2 < 0 ? q1 : Math.min(q1, q2);
    if (q < 0 || q > gt) return gt;
    q = src.indexOf(src[q]!, q + 1);
    if (q < 0) return gt;
    i = q + 1;
  }
}

// ----- navigation helpers ---------------------------------------------------------------------

/** The document element of a parsed tree. */
export function rootOf(doc: XEl): XEl {
  return doc.children[0] ?? doc;
}

export function kid(el: XEl | undefined, name: string): XEl | undefined {
  if (!el) return undefined;
  for (const c of el.children) if (c.name === name) return c;
  return undefined;
}

export function kids(el: XEl | undefined, name: string): XEl[] {
  return el ? el.children.filter((c) => c.name === name) : [];
}

/** Attribute by local name (ignores prefixes like r:id). */
export function at(el: XEl | undefined, name: string): string | undefined {
  if (!el) return undefined;
  const v = el.attrs[name];
  if (v !== undefined) return v;
  for (const k in el.attrs) {
    const i = k.indexOf(':');
    if (i >= 0 && k.slice(i + 1) === name && k.slice(0, i) !== 'xmlns') return el.attrs[k];
  }
  return undefined;
}

export function numAt(el: XEl | undefined, name: string): number | undefined {
  const v = at(el, name);
  if (v === undefined || v === '') return undefined;
  const n = +v;
  return Number.isFinite(n) ? n : undefined;
}

export function boolAt(el: XEl | undefined, name: string): boolean | undefined {
  const v = at(el, name);
  if (v === undefined) return undefined;
  return v === '1' || v === 'true' || v === 'on';
}

/** `val` attribute of a child (common OOXML pattern <sz val="11"/>). */
export function childVal(el: XEl | undefined, name: string): string | undefined {
  return at(kid(el, name), 'val');
}

/** Raw source of an element. */
export function rawOf(src: string, el: XEl): string {
  return src.slice(el.start, el.end);
}

/** Source of the root start tag (e.g. `<worksheet xmlns=... mc:Ignorable=...>`). */
export function startTagOf(src: string, el: XEl): string {
  const gt = findTagEnd(src, el.start);
  const t = src.slice(el.start, gt + 1);
  return t.endsWith('/>') ? t.slice(0, -2) + '>' : t;
}

/** Serialise attributes: `{a: 1, b: undefined}` -> ` a="1"`. */
export function attrs(a: Record<string, string | number | boolean | undefined | null>): string {
  let s = '';
  for (const k in a) {
    const v = a[k];
    if (v === undefined || v === null) continue;
    s += ` ${k}="${escapeAttr(typeof v === 'boolean' ? (v ? '1' : '0') : String(v))}"`;
  }
  return s;
}

/** Replace (or add) one attribute in a raw start tag of an element. */
export function setRawAttr(raw: string, name: string, value: string): string {
  const gt = findTagEnd(raw, 0);
  let tag = raw.slice(0, gt + 1);
  const rest = raw.slice(gt + 1);
  const re = new RegExp(`(\\s${name.replace(/[.:]/g, '\\$&')}=)("[^"]*"|'[^']*')`);
  if (re.test(tag)) tag = tag.replace(re, `$1"${escapeAttr(value)}"`);
  else {
    const close = tag.endsWith('/>') ? tag.length - 2 : tag.length - 1;
    tag = tag.slice(0, close) + ` ${name}="${escapeAttr(value)}"` + tag.slice(close);
  }
  return tag + rest;
}

export const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/**
 * Unprefixed start tag for a root element, keeping all its attributes / namespace declarations and
 * guaranteeing the default namespace (so regenerated unprefixed children are in the right namespace).
 */
export function rootStartTag(el: XEl, defaultNs = NS_MAIN): string {
  const a: Record<string, string> = { ...el.attrs };
  if (!a['xmlns']) a['xmlns'] = defaultNs;
  if (!a['xmlns:r']) a['xmlns:r'] = NS_REL;
  return `<${el.name}${attrs(a)}>`;
}
