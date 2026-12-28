/**
 * A small, fast, non-validating XML scanner producing a light element tree with source offsets.
 *
 * Why not DOMParser: it is unavailable in Web Workers, allocates a full DOM, and re-serialising unknown nodes
 * needs XMLSerializer (which re-declares namespaces). Offsets let us keep unknown XML as exact source slices.
 *
 * Element and attribute names are normalised to canonical prefixes by namespace URI (w:, r:, wp:, a:, pic:, mc:,
 * ...), so code can match 'w:p' even if a producer used another prefix. Raw slices keep the original text.
 */

export interface XEl {
  /** Normalised qualified name, e.g. 'w:p'. */
  name: string;
  /** Attributes by normalised qualified name, entity-decoded. */
  attrs: Record<string, string>;
  /** Child elements and text (text only where significant, see TEXT_ELEMENTS). */
  children: (XEl | string)[];
  /** Offsets into the source: element start '<', end of start tag (after '>'), start of end tag, end (after '>'). */
  s: number;
  o: number;
  c: number;
  e: number;
}

const CANONICAL: Record<string, string> = {
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main': 'w',
  'http://purl.oclc.org/ooxml/wordprocessingml/main': 'w',
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships': 'r',
  'http://purl.oclc.org/ooxml/officeDocument/relationships': 'r',
  'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing': 'wp',
  'http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing': 'wp',
  'http://schemas.openxmlformats.org/drawingml/2006/main': 'a',
  'http://purl.oclc.org/ooxml/drawingml/main': 'a',
  'http://schemas.openxmlformats.org/drawingml/2006/picture': 'pic',
  'http://purl.oclc.org/ooxml/drawingml/picture': 'pic',
  'http://schemas.openxmlformats.org/markup-compatibility/2006': 'mc',
  'http://schemas.microsoft.com/office/word/2010/wordml': 'w14',
  'http://schemas.openxmlformats.org/officeDocument/2006/math': 'm',
  'urn:schemas-microsoft-com:vml': 'v',
  'urn:schemas-microsoft-com:office:office': 'o',
  'http://schemas.openxmlformats.org/package/2006/relationships': '',
  'http://schemas.openxmlformats.org/package/2006/content-types': '',
  'http://www.w3.org/XML/1998/namespace': 'xml',
};

/** Elements whose whitespace-only text is significant. */
const TEXT_ELEMENTS = new Set(['w:t', 'w:delText', 'w:instrText', 'w:delInstrText', 'a:t', 'm:t']);

const ENTITY: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

export function decodeEntities(s: string): string {
  if (s.indexOf('&') < 0) return s;
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-z]+);/g, (m, g: string) => {
    if (g[0] === '#') {
      const code = g[1] === 'x' ? parseInt(g.slice(2), 16) : parseInt(g.slice(1), 10);
      return Number.isFinite(code) ? String.fromCodePoint(code) : m;
    }
    return ENTITY[g] ?? m;
  });
}

/** The author named in a tracked change's start tag, in either kind of quotes and with entities read. */
export function revisionAuthor(tag: string): string | undefined {
  const m = /\sw:author=(?:"([^"]*)"|'([^']*)')/.exec(tag);
  return m ? decodeEntities(m[1] ?? m[2]) : undefined;
}

type Scope = Map<string, string>; // original prefix → canonical prefix ('' key = default namespace)

function canonicalName(qn: string, scope: Scope, isAttr: boolean): string {
  const i = qn.indexOf(':');
  if (i < 0) {
    if (isAttr) return qn;
    const d = scope.get('');
    return d ? d + ':' + qn : qn;
  }
  const p = qn.slice(0, i);
  if (p === 'xmlns') return qn;
  const c = scope.get(p);
  if (c === undefined || c === p) return qn;
  return c ? c + ':' + qn.slice(i + 1) : qn.slice(i + 1);
}

/** Parse an XML document; returns the root element. Throws on gross malformation. */
export function scanXml(src: string): XEl {
  const stack: XEl[] = [];
  const scopes: Scope[] = [new Map([['xml', 'xml']])];
  let root: XEl | null = null;
  let i = 0;
  const n = src.length;
  while (i < n) {
    const lt = src.indexOf('<', i);
    if (lt < 0) break;
    if (lt > i && stack.length) {
      const top = stack[stack.length - 1];
      const raw = src.slice(i, lt);
      if (TEXT_ELEMENTS.has(top.name) || raw.trim()) top.children.push(decodeEntities(raw));
    }
    const c1 = src.charCodeAt(lt + 1);
    if (c1 === 63 /* ? */) {
      const end = src.indexOf('?>', lt + 2);
      i = end < 0 ? n : end + 2;
      continue;
    }
    if (c1 === 33 /* ! */) {
      if (src.startsWith('<!--', lt)) {
        const end = src.indexOf('-->', lt + 4);
        i = end < 0 ? n : end + 3;
      } else if (src.startsWith('<![CDATA[', lt)) {
        const end = src.indexOf(']]>', lt + 9);
        const text = src.slice(lt + 9, end < 0 ? n : end);
        if (stack.length) stack[stack.length - 1].children.push(text);
        i = end < 0 ? n : end + 3;
      } else {
        const end = src.indexOf('>', lt + 2);
        i = end < 0 ? n : end + 1;
      }
      continue;
    }
    if (c1 === 47 /* / */) {
      const end = src.indexOf('>', lt + 2);
      const el = stack.pop();
      if (!el) throw new Error('Invalid XML: unexpected end tag at ' + lt);
      el.c = lt;
      el.e = end + 1;
      if ((el as XElScoped).__scoped) scopes.pop();
      i = end + 1;
      continue;
    }
    // start tag
    let j = lt + 1;
    while (j < n) {
      const ch = src.charCodeAt(j);
      if (ch === 32 || ch === 9 || ch === 10 || ch === 13 || ch === 47 || ch === 62) break;
      j++;
    }
    const qn = src.slice(lt + 1, j);
    // attributes
    const rawAttrs: [string, string][] = [];
    let selfClose = false;
    let scoped = false;
    for (;;) {
      while (j < n) {
        const ch = src.charCodeAt(j);
        if (ch !== 32 && ch !== 9 && ch !== 10 && ch !== 13) break;
        j++;
      }
      const ch = src.charCodeAt(j);
      if (ch === 62 /* > */) {
        j++;
        break;
      }
      if (ch === 47 /* / */) {
        selfClose = true;
        j = src.indexOf('>', j) + 1;
        break;
      }
      if (j >= n) throw new Error('Invalid XML: unterminated tag at ' + lt);
      const eq = src.indexOf('=', j);
      const an = src.slice(j, eq).trim();
      let q = eq + 1;
      while (src.charCodeAt(q) === 32 || src.charCodeAt(q) === 10 || src.charCodeAt(q) === 13 || src.charCodeAt(q) === 9) q++;
      const quote = src[q];
      const vEnd = src.indexOf(quote, q + 1);
      if (vEnd < 0) throw new Error('Invalid XML: unterminated attribute at ' + j);
      const av = decodeEntities(src.slice(q + 1, vEnd));
      rawAttrs.push([an, av]);
      if (an === 'xmlns' || an.startsWith('xmlns:')) scoped = true;
      j = vEnd + 1;
    }
    if (scoped) {
      const sc: Scope = new Map(scopes[scopes.length - 1]);
      for (const [an, av] of rawAttrs) {
        if (an === 'xmlns') sc.set('', CANONICAL[av] ?? '');
        else if (an.startsWith('xmlns:')) {
          const p = an.slice(6);
          sc.set(p, CANONICAL[av] ?? p);
        }
      }
      scopes.push(sc);
    }
    const scope = scopes[scopes.length - 1];
    const attrs: Record<string, string> = {};
    for (const [an, av] of rawAttrs) attrs[canonicalName(an, scope, true)] = av;
    const el: XEl = { name: canonicalName(qn, scope, false), attrs, children: [], s: lt, o: j, c: j, e: j };
    if (stack.length) stack[stack.length - 1].children.push(el);
    else if (!root) root = el;
    if (selfClose) {
      if (scoped) scopes.pop();
    } else {
      if (scoped) (el as XElScoped).__scoped = true;
      stack.push(el);
    }
    i = j;
  }
  if (!root) throw new Error('Invalid XML: no root element');
  if (stack.length) throw new Error('Invalid XML: unclosed <' + stack[stack.length - 1].name + '>');
  return root;
}

interface XElScoped extends XEl {
  __scoped?: boolean;
}

// ---------------------------------------------------------------- tree helpers

export function kids(el: XEl): XEl[] {
  const out: XEl[] = [];
  for (const c of el.children) if (typeof c !== 'string') out.push(c);
  return out;
}

export function kid(el: XEl | undefined | null, name: string): XEl | undefined {
  if (!el) return undefined;
  for (const c of el.children) if (typeof c !== 'string' && c.name === name) return c;
  return undefined;
}

/** First descendant with the given name (depth-first). */
export function find(el: XEl, name: string): XEl | undefined {
  for (const c of el.children) {
    if (typeof c === 'string') continue;
    if (c.name === name) return c;
    const f = find(c, name);
    if (f) return f;
  }
  return undefined;
}

export function textOf(el: XEl): string {
  let s = '';
  for (const c of el.children) s += typeof c === 'string' ? c : textOf(c);
  return s;
}

/** Source slice of an element. */
export function rawOf(src: string, el: XEl): string {
  return src.slice(el.s, el.e);
}

/** Raw attribute text of the start tag (between the name and '>' / '/>'), e.g. ' w:rsidR="00AB"'. */
export function rawAttrsOf(src: string, el: XEl): string {
  let start = el.s + 1;
  while (start < el.o) {
    const ch = src.charCodeAt(start);
    if (ch === 32 || ch === 9 || ch === 10 || ch === 13 || ch === 47 || ch === 62) break;
    start++;
  }
  let end = el.o - 1;
  if (src.charCodeAt(end - 1) === 47) end--;
  const s = src.slice(start, end);
  return s.trim() ? ' ' + s.trim() : '';
}
