/** StyleSheet -> styles.xml. Records read from the file are re-emitted from their raw XML. */
import type { Alignment, Border, BorderEdge, Color, Dxf, Fill, Font, Xf } from '../model/types';
import type { StyleSheet } from '../model/styles';
import { attrs, escapeAttr } from './xmlTree';

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export function colorXml(tag: string, c: Color | undefined): string {
  if (!c) return '';
  return `<${tag}${attrs({ auto: c.auto ? '1' : undefined, rgb: c.rgb, theme: c.theme, indexed: c.indexed, tint: c.tint })}/>`;
}

/** Font properties; `run` = rich-text run (<rPr>, which uses rFont instead of name). */
export function fontInner(f: Font, run = false): string {
  let s = '';
  if (f.b) s += '<b/>';
  if (f.i) s += '<i/>';
  if (f.strike) s += '<strike/>';
  if (f.condense) s += '<condense/>';
  if (f.extend) s += '<extend/>';
  if (f.outline) s += '<outline/>';
  if (f.shadow) s += '<shadow/>';
  if (f.u) s += f.u === 'single' ? '<u/>' : `<u val="${f.u}"/>`;
  if (f.vertAlign) s += `<vertAlign val="${f.vertAlign}"/>`;
  if (f.sz !== undefined) s += `<sz val="${f.sz}"/>`;
  s += colorXml('color', f.color);
  if (f.name !== undefined) s += `<${run ? 'rFont' : 'name'} val="${escapeAttr(f.name)}"/>`;
  if (f.family !== undefined) s += `<family val="${f.family}"/>`;
  if (f.charset !== undefined) s += `<charset val="${f.charset}"/>`;
  if (f.scheme) s += `<scheme val="${f.scheme}"/>`;
  return s;
}

export function fillXml(f: Fill): string {
  if (f.gradient) {
    const g = f.gradient;
    const stops = g.stops.map((st) => `<stop position="${st.position}">${colorXml('color', st.color)}</stop>`).join('');
    return `<fill><gradientFill${attrs({ type: g.type, degree: g.degree })}>${stops}</gradientFill></fill>`;
  }
  const inner = colorXml('fgColor', f.fg) + colorXml('bgColor', f.bg);
  const pt = f.patternType ?? 'none';
  return inner ? `<fill><patternFill patternType="${pt}">${inner}</patternFill></fill>` : `<fill><patternFill patternType="${pt}"/></fill>`;
}

function edgeXml(tag: string, e: BorderEdge | undefined): string {
  if (!e?.style) return `<${tag}/>`;
  const c = colorXml('color', e.color);
  return c ? `<${tag} style="${e.style}">${c}</${tag}>` : `<${tag} style="${e.style}"/>`;
}

export function borderXml(b: Border): string {
  return (
    `<border${attrs({ diagonalUp: b.diagonalUp ? '1' : undefined, diagonalDown: b.diagonalDown ? '1' : undefined })}>` +
    edgeXml('left', b.left) + edgeXml('right', b.right) + edgeXml('top', b.top) + edgeXml('bottom', b.bottom) +
    edgeXml('diagonal', b.diagonal) + '</border>'
  );
}

export function alignmentXml(a: Alignment | undefined): string {
  if (!a) return '';
  const s = attrs({
    horizontal: a.horizontal, vertical: a.vertical, textRotation: a.textRotation, wrapText: a.wrapText ? '1' : undefined,
    indent: a.indent, shrinkToFit: a.shrinkToFit ? '1' : undefined, readingOrder: a.readingOrder,
  });
  return s ? `<alignment${s}/>` : '';
}

function xfXml(x: Xf, cellXf: boolean): string {
  const ap = x.apply ?? {};
  const b = (v: boolean | undefined): string | undefined => (v === undefined ? undefined : v ? '1' : '0');
  const head = attrs({
    numFmtId: x.numFmtId, fontId: x.fontId, fillId: x.fillId, borderId: x.borderId,
    xfId: cellXf ? x.xfId ?? 0 : undefined, quotePrefix: x.quotePrefix ? '1' : undefined,
    applyNumberFormat: b(ap.numberFormat), applyFont: b(ap.font), applyFill: b(ap.fill), applyBorder: b(ap.border),
    applyAlignment: b(ap.alignment), applyProtection: b(ap.protection),
  });
  let inner = alignmentXml(x.alignment);
  if (x.protection) inner += `<protection${attrs({ locked: x.protection.locked, hidden: x.protection.hidden })}/>`;
  return inner ? `<xf${head}>${inner}</xf>` : `<xf${head}/>`;
}

function dxfXml(d: Dxf): string {
  let s = '<dxf>';
  if (d.font) s += `<font>${fontInner(d.font)}</font>`;
  if (d.numFmt) s += `<numFmt numFmtId="${d.numFmt.id}" formatCode="${escapeAttr(d.numFmt.code)}"/>`;
  if (d.fill) {
    // In dxfs a solid fill's visible colour is bgColor.
    const f = d.fill;
    const fill: Fill = f.patternType === 'solid' && f.fg && !f.bg ? { patternType: 'solid', bg: f.fg } : f;
    s += fillXml(fill);
  }
  if (d.alignment) s += alignmentXml(d.alignment);
  if (d.border) s += borderXml(d.border);
  return s + '</dxf>';
}

function section<T>(name: string, items: T[], raw: (string | undefined)[], gen: (t: T) => string, extra = ''): string {
  if (!items.length) return '';
  let body = '';
  for (let i = 0; i < items.length; i++) body += raw[i] ?? gen(items[i]!);
  return `<${name} count="${items.length}"${extra}>${body}</${name}>`;
}

const ORDER = ['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'cellStyles', 'dxfs', 'tableStyles', 'colors', 'extLst'];

export function writeStyles(s: StyleSheet): string {
  const parts = new Map<string, string>();
  const custom = [...s.numFmts].sort((a, b) => a[0] - b[0]);
  if (custom.length) {
    parts.set(
      'numFmts',
      `<numFmts count="${custom.length}">` +
        custom.map(([id, code]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttr(code)}"/>`).join('') +
        '</numFmts>'
    );
  }
  parts.set('fonts', section('fonts', s.fonts.items, s.fonts.raw, (f) => `<font>${fontInner(f)}</font>`));
  parts.set('fills', section('fills', s.fills.items, s.fills.raw, fillXml));
  parts.set('borders', section('borders', s.borders.items, s.borders.raw, borderXml));
  const styleXfs = s.cellStyleXfs.items.length ? s.cellStyleXfs : null;
  parts.set(
    'cellStyleXfs',
    styleXfs
      ? section('cellStyleXfs', styleXfs.items, styleXfs.raw, (x) => xfXml(x, false))
      : '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
  );
  parts.set('cellXfs', section('cellXfs', s.cellXfs.items, s.cellXfs.raw, (x) => xfXml(x, true)));
  if (s.dxfs.items.length) parts.set('dxfs', section('dxfs', s.dxfs.items, s.dxfs.raw, dxfXml));
  for (const [name, xml] of s.rawSections) if (!parts.has(name)) parts.set(name, xml);

  let body = '';
  for (const name of ORDER) body += parts.get(name) ?? '';
  for (const [name, xml] of parts) if (!ORDER.includes(name)) body = body.replace(/(<extLst[\s>])|$/, (m) => xml + m);
  const root = s.rootTag || `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">`;
  const rootName = /^<([^\s>]+)/.exec(root)![1]!;
  return XML_HEADER + root + body + `</${rootName}>`;
}
