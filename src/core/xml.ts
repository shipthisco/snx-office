/** Small XML helpers shared by the OOXML readers and writers. Uses the platform DOMParser. */
export const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  s: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
} as const;

export function parseXml(text: string): Document {
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  const err = doc.getElementsByTagName('parsererror')[0];
  if (err) throw new Error('Invalid XML: ' + err.textContent?.slice(0, 200));
  return doc;
}

/** Direct children with the given local name (namespace prefix ignored). */
export function children(el: Element, local?: string): Element[] {
  const out: Element[] = [];
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) {
    if (!local || c.localName === local) out.push(c);
  }
  return out;
}

export function child(el: Element | null | undefined, local: string): Element | null {
  if (!el) return null;
  for (let c = el.firstElementChild; c; c = c.nextElementSibling) if (c.localName === local) return c;
  return null;
}

/** Attribute by local name, ignoring prefix (w:val, r:id, val). */
export function attr(el: Element | null | undefined, local: string): string | null {
  if (!el) return null;
  if (el.hasAttribute(local)) return el.getAttribute(local);
  for (const a of Array.from(el.attributes)) if (a.localName === local) return a.value;
  return null;
}

export function escapeXml(s: string): string {
  return s.replace(/[&<>"]/g, (c) => (c === '&' ? '&amp;' : c === '<' ? '&lt;' : c === '>' ? '&gt;' : '&quot;'));
}

/** A tiny string builder for writing XML without a DOM. */
export function el(name: string, attrs: Record<string, string | number | boolean | null | undefined> = {}, body?: string): string {
  let s = '<' + name;
  for (const [k, v] of Object.entries(attrs)) if (v != null && v !== false) s += ` ${k}="${escapeXml(String(v))}"`;
  return body == null || body === '' ? s + '/>' : `${s}>${body}</${name}>`;
}

export const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
