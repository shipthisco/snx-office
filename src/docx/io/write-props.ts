/**
 * Serialising props to XML. Word validates child order of pPr/rPr/tblPr/... against the schema sequence, so known
 * and raw (unknown) children are merged and sorted by the schema order below.
 */
import type {
  AttrBag, Border, CellMargins, CellProps, ColorVal, ParaProps, RawChild, RowProps, RunProps, Section, Shading, TableProps, Width,
} from '../model/types';
import { escapeXml } from '../../core/xml';

const RPR_ORDER = ['w:rStyle', 'w:rFonts', 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps', 'w:strike', 'w:dstrike', 'w:outline',
  'w:shadow', 'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden', 'w:color', 'w:spacing', 'w:w', 'w:kern',
  'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em',
  'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath', 'w:rPrChange'];
const PPR_ORDER = ['w:pStyle', 'w:keepNext', 'w:keepLines', 'w:pageBreakBefore', 'w:framePr', 'w:widowControl', 'w:numPr',
  'w:suppressLineNumbers', 'w:pBdr', 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap', 'w:overflowPunct',
  'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi', 'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind',
  'w:contextualSpacing', 'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap',
  'w:outlineLvl', 'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange'];
const TBLPR_ORDER = ['w:tblStyle', 'w:tblpPr', 'w:tblOverlap', 'w:bidiVisual', 'w:tblStyleRowBandSize', 'w:tblStyleColBandSize', 'w:tblW',
  'w:jc', 'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders', 'w:shd', 'w:tblLayout', 'w:tblCellMar', 'w:tblLook', 'w:tblCaption',
  'w:tblDescription', 'w:tblPrChange'];
const TRPR_ORDER = ['w:cnfStyle', 'w:divId', 'w:gridBefore', 'w:gridAfter', 'w:wBefore', 'w:wAfter', 'w:cantSplit', 'w:trHeight',
  'w:tblHeader', 'w:tblCellSpacing', 'w:jc', 'w:hidden', 'w:ins', 'w:del', 'w:trPrChange'];
const TCPR_ORDER = ['w:cnfStyle', 'w:tcW', 'w:gridSpan', 'w:hMerge', 'w:vMerge', 'w:tcBorders', 'w:shd', 'w:noWrap', 'w:tcMar',
  'w:textDirection', 'w:tcFitText', 'w:vAlign', 'w:hideMark', 'w:headers', 'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange'];
const SECT_ORDER = ['w:headerReference', 'w:footerReference', 'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz', 'w:pgMar', 'w:paperSrc',
  'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg', 'w:textDirection', 'w:bidi',
  'w:rtlGutter', 'w:docGrid', 'w:printerSettings', 'w:sectPrChange'];

const orderMaps = new Map<string[], Map<string, number>>();
function orderOf(order: string[]): Map<string, number> {
  let m = orderMaps.get(order);
  if (!m) orderMaps.set(order, (m = new Map(order.map((n, i) => [n, i]))));
  return m;
}

/** Merge known children with raw extras and sort them into schema order (stable). */
function assemble(order: string[], items: RawChild[], extras: RawChild[] | undefined): string {
  const all = extras?.length ? items.concat(extras) : items;
  if (!all.length) return '';
  const m = orderOf(order);
  const keyed = all.map((c, i) => ({ c, k: m.get(c.name) ?? 1000, i }));
  keyed.sort((a, b) => a.k - b.k || a.i - b.i);
  let s = '';
  for (const { c } of keyed) s += c.xml;
  return s;
}

/** Build an element: attrs with undefined values are skipped. */
export function tag(name: string, attrs: Record<string, string | number | undefined>, body = ''): string {
  let s = '<' + name;
  for (const k in attrs) {
    const v = attrs[k];
    if (v !== undefined) s += ` ${k}="${escapeXml(String(v))}"`;
  }
  return body ? `${s}>${body}</${name}>` : s + '/>';
}

const item = (name: string, attrs: Record<string, string | number | undefined> = {}, body = ''): RawChild => ({ name, xml: tag(name, attrs, body) });
const val = (name: string, v: string | number): RawChild => item(name, { 'w:val': v });
const onoff = (name: string, v: boolean): RawChild => item(name, v ? {} : { 'w:val': '0' });

function bagAttrs(b: AttrBag): Record<string, string> {
  return b;
}

export function borderXml(name: string, b: Border): string {
  return tag(name, {
    'w:val': b.val,
    'w:sz': b.sz,
    'w:space': b.space,
    'w:color': b.color,
    'w:themeColor': b.themeColor,
    'w:themeTint': b.themeTint,
    'w:themeShade': b.themeShade,
    'w:shadow': b.shadow === undefined ? undefined : b.shadow ? '1' : '0',
    'w:frame': b.frame === undefined ? undefined : b.frame ? '1' : '0',
  });
}

function shdXml(s: Shading): string {
  return tag('w:shd', {
    'w:val': s.val ?? 'clear',
    'w:color': s.color,
    'w:fill': s.fill,
    'w:themeColor': s.themeColor,
    'w:themeTint': s.themeTint,
    'w:themeShade': s.themeShade,
    'w:themeFill': s.themeFill,
    'w:themeFillTint': s.themeFillTint,
    'w:themeFillShade': s.themeFillShade,
  });
}

function colorXml(c: ColorVal): string {
  return tag('w:color', { 'w:val': c.val ?? 'auto', 'w:themeColor': c.themeColor, 'w:themeTint': c.themeTint, 'w:themeShade': c.themeShade });
}

function widthXml(name: string, w: Width): string {
  return tag(name, { 'w:w': w.w, 'w:type': w.type });
}

function bordersXml(name: string, b: Record<string, Border | undefined>, order: string[]): string {
  let s = '';
  for (const k of order) {
    const x = b[k];
    if (x) s += borderXml('w:' + k, x);
  }
  return s ? `<${name}>${s}</${name}>` : '';
}

function marginsXml(name: string, m: CellMargins): string {
  let s = '';
  for (const k of ['top', 'left', 'bottom', 'right'] as const) if (m[k]) s += widthXml('w:' + k, m[k]!);
  return s ? `<${name}>${s}</${name}>` : '';
}

const RUN_BOOLS = ['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'vanish', 'webHidden', 'rtl', 'cs'] as const;

const rPrCache = new WeakMap<RunProps, string>();

/** <w:rPr>…</w:rPr> or '' when empty. Cached per (immutable) props object. */
export function runPropsXml(r: RunProps | undefined): string {
  if (!r) return '';
  const hit = rPrCache.get(r);
  if (hit !== undefined) return hit;
  const out: RawChild[] = [];
  if (r.rStyle) out.push(val('w:rStyle', r.rStyle));
  if (r.rFonts) {
    const f = r.rFonts;
    out.push(item('w:rFonts', {
      'w:ascii': f.ascii, 'w:hAnsi': f.hAnsi, 'w:eastAsia': f.eastAsia, 'w:cs': f.cs, 'w:asciiTheme': f.asciiTheme,
      'w:hAnsiTheme': f.hAnsiTheme, 'w:eastAsiaTheme': f.eastAsiaTheme, 'w:cstheme': f.cstheme, 'w:hint': f.hint,
    }));
  }
  for (const k of RUN_BOOLS) if (r[k] !== undefined) out.push(onoff('w:' + k, r[k]!));
  if (r.color) out.push({ name: 'w:color', xml: colorXml(r.color) });
  if (r.spacing !== undefined) out.push(val('w:spacing', r.spacing));
  if (r.w !== undefined) out.push(val('w:w', r.w));
  if (r.kern !== undefined) out.push(val('w:kern', r.kern));
  if (r.position !== undefined) out.push(val('w:position', r.position));
  if (r.sz !== undefined) out.push(val('w:sz', r.sz));
  if (r.szCs !== undefined) out.push(val('w:szCs', r.szCs));
  if (r.highlight) out.push(val('w:highlight', r.highlight));
  if (r.u) out.push(item('w:u', { 'w:val': r.u.val, 'w:color': r.u.color, 'w:themeColor': r.u.themeColor }));
  if (r.bdr) out.push({ name: 'w:bdr', xml: borderXml('w:bdr', r.bdr) });
  if (r.shd) out.push({ name: 'w:shd', xml: shdXml(r.shd) });
  if (r.vertAlign) out.push(val('w:vertAlign', r.vertAlign));
  if (r.lang) out.push(item('w:lang', { 'w:val': r.lang.val, 'w:eastAsia': r.lang.eastAsia, 'w:bidi': r.lang.bidi }));
  const body = assemble(RPR_ORDER, out, r.extras);
  const s = body ? `<w:rPr>${body}</w:rPr>` : '';
  rPrCache.set(r, s);
  return s;
}

/** <w:pPr>…</w:pPr> including an optional sectPr XML, or '' when empty. */
export function paraPropsXml(p: ParaProps | undefined, sectPrXml = ''): string {
  const out: RawChild[] = [];
  if (p) {
    if (p.styleId) out.push(val('w:pStyle', p.styleId));
    if (p.keepNext !== undefined) out.push(onoff('w:keepNext', p.keepNext));
    if (p.keepLines !== undefined) out.push(onoff('w:keepLines', p.keepLines));
    if (p.pageBreakBefore !== undefined) out.push(onoff('w:pageBreakBefore', p.pageBreakBefore));
    if (p.widowControl !== undefined) out.push(onoff('w:widowControl', p.widowControl));
    if (p.numPr) {
      let s = '';
      if (p.numPr.ilvl !== undefined) s += tag('w:ilvl', { 'w:val': p.numPr.ilvl });
      if (p.numPr.numId !== undefined) s += tag('w:numId', { 'w:val': p.numPr.numId });
      out.push({ name: 'w:numPr', xml: `<w:numPr>${s}</w:numPr>` });
    }
    if (p.suppressLineNumbers !== undefined) out.push(onoff('w:suppressLineNumbers', p.suppressLineNumbers));
    if (p.borders) {
      const x = bordersXml('w:pBdr', p.borders as Record<string, Border | undefined>, ['top', 'left', 'bottom', 'right', 'between', 'bar']);
      if (x) out.push({ name: 'w:pBdr', xml: x });
    }
    if (p.shd) out.push({ name: 'w:shd', xml: shdXml(p.shd) });
    if (p.tabs?.length) {
      const t = p.tabs.map((x) => tag('w:tab', { 'w:val': x.val, 'w:leader': x.leader, 'w:pos': x.pos })).join('');
      out.push({ name: 'w:tabs', xml: `<w:tabs>${t}</w:tabs>` });
    }
    if (p.bidi !== undefined) out.push(onoff('w:bidi', p.bidi));
    if (p.spacing) {
      const s = p.spacing;
      out.push(item('w:spacing', {
        'w:before': s.before, 'w:beforeLines': s.beforeLines, 'w:beforeAutospacing': s.beforeAutospacing === undefined ? undefined : s.beforeAutospacing ? '1' : '0',
        'w:after': s.after, 'w:afterLines': s.afterLines, 'w:afterAutospacing': s.afterAutospacing === undefined ? undefined : s.afterAutospacing ? '1' : '0',
        'w:line': s.line, 'w:lineRule': s.lineRule,
      }));
    }
    if (p.ind) {
      const i = p.ind;
      out.push(item('w:ind', {
        'w:left': i.left, 'w:leftChars': i.leftChars, 'w:start': i.start, 'w:right': i.right, 'w:rightChars': i.rightChars, 'w:end': i.end,
        'w:hanging': i.hanging, 'w:hangingChars': i.hangingChars, 'w:firstLine': i.firstLine, 'w:firstLineChars': i.firstLineChars,
      }));
    }
    if (p.contextualSpacing !== undefined) out.push(onoff('w:contextualSpacing', p.contextualSpacing));
    if (p.jc) out.push(val('w:jc', p.jc));
    if (p.textAlignment) out.push(val('w:textAlignment', p.textAlignment));
    if (p.outlineLvl !== undefined) out.push(val('w:outlineLvl', p.outlineLvl));
    const rpr = runPropsXml(p.rPr);
    if (rpr) out.push({ name: 'w:rPr', xml: rpr });
  }
  if (sectPrXml) out.push({ name: 'w:sectPr', xml: sectPrXml });
  const body = assemble(PPR_ORDER, out, p?.extras);
  return body ? `<w:pPr>${body}</w:pPr>` : '';
}

export function tablePropsXml(t: TableProps): string {
  const out: RawChild[] = [];
  if (t.style) out.push(val('w:tblStyle', t.style));
  if (t.w) out.push({ name: 'w:tblW', xml: widthXml('w:tblW', t.w) });
  if (t.jc) out.push(val('w:jc', t.jc));
  if (t.cellSpacing) out.push({ name: 'w:tblCellSpacing', xml: widthXml('w:tblCellSpacing', t.cellSpacing) });
  if (t.ind) out.push({ name: 'w:tblInd', xml: widthXml('w:tblInd', t.ind) });
  if (t.borders) {
    const x = bordersXml('w:tblBorders', t.borders as Record<string, Border | undefined>, ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']);
    if (x) out.push({ name: 'w:tblBorders', xml: x });
  }
  if (t.shd) out.push({ name: 'w:shd', xml: shdXml(t.shd) });
  if (t.layout) out.push(item('w:tblLayout', { 'w:type': t.layout }));
  if (t.cellMar) {
    const x = marginsXml('w:tblCellMar', t.cellMar);
    if (x) out.push({ name: 'w:tblCellMar', xml: x });
  }
  if (t.look) {
    const l = t.look;
    const b = (x: boolean | undefined): string | undefined => (x === undefined ? undefined : x ? '1' : '0');
    out.push(item('w:tblLook', {
      'w:val': l.val, 'w:firstRow': b(l.firstRow), 'w:lastRow': b(l.lastRow), 'w:firstColumn': b(l.firstColumn),
      'w:lastColumn': b(l.lastColumn), 'w:noHBand': b(l.noHBand), 'w:noVBand': b(l.noVBand),
    }));
  }
  return `<w:tblPr>${assemble(TBLPR_ORDER, out, t.extras)}</w:tblPr>`;
}

export function rowPropsXml(r: RowProps): string {
  const out: RawChild[] = [];
  if (r.gridBefore !== undefined) out.push(val('w:gridBefore', r.gridBefore));
  if (r.gridAfter !== undefined) out.push(val('w:gridAfter', r.gridAfter));
  if (r.wBefore) out.push({ name: 'w:wBefore', xml: widthXml('w:wBefore', r.wBefore) });
  if (r.wAfter) out.push({ name: 'w:wAfter', xml: widthXml('w:wAfter', r.wAfter) });
  if (r.cantSplit !== undefined) out.push(onoff('w:cantSplit', r.cantSplit));
  if (r.height) out.push(item('w:trHeight', { 'w:val': r.height.val, 'w:hRule': r.height.rule }));
  if (r.header !== undefined) out.push(onoff('w:tblHeader', r.header));
  if (r.cellSpacing) out.push({ name: 'w:tblCellSpacing', xml: widthXml('w:tblCellSpacing', r.cellSpacing) });
  if (r.jc) out.push(val('w:jc', r.jc));
  if (r.hidden !== undefined) out.push(onoff('w:hidden', r.hidden));
  const body = assemble(TRPR_ORDER, out, r.extras);
  return body ? `<w:trPr>${body}</w:trPr>` : '';
}

export function cellPropsXml(c: CellProps): string {
  const out: RawChild[] = [];
  if (c.w) out.push({ name: 'w:tcW', xml: widthXml('w:tcW', c.w) });
  if (c.gridSpan !== undefined && c.gridSpan > 1) out.push(val('w:gridSpan', c.gridSpan));
  if (c.hMerge) out.push(item('w:hMerge', c.hMerge === 'restart' ? { 'w:val': 'restart' } : {}));
  if (c.vMerge) out.push(item('w:vMerge', c.vMerge === 'restart' ? { 'w:val': 'restart' } : {}));
  if (c.borders) {
    const x = bordersXml('w:tcBorders', c.borders as Record<string, Border | undefined>, ['top', 'left', 'bottom', 'right', 'insideH', 'insideV', 'tl2br', 'tr2bl']);
    if (x) out.push({ name: 'w:tcBorders', xml: x });
  }
  if (c.shd) out.push({ name: 'w:shd', xml: shdXml(c.shd) });
  if (c.noWrap !== undefined) out.push(onoff('w:noWrap', c.noWrap));
  if (c.mar) {
    const x = marginsXml('w:tcMar', c.mar);
    if (x) out.push({ name: 'w:tcMar', xml: x });
  }
  if (c.textDirection) out.push(val('w:textDirection', c.textDirection));
  if (c.fitText !== undefined) out.push(onoff('w:tcFitText', c.fitText));
  if (c.vAlign) out.push(val('w:vAlign', c.vAlign));
  if (c.hideMark !== undefined) out.push(onoff('w:hideMark', c.hideMark));
  const body = assemble(TCPR_ORDER, out, c.extras);
  return body ? `<w:tcPr>${body}</w:tcPr>` : '';
}

/** <w:sectPr>. `relId(path)` returns the relationship id for a header/footer part. */
export function sectionXml(s: Section, relId: (path: string) => string): string {
  const out: RawChild[] = [];
  for (const type of ['default', 'first', 'even'] as const) {
    const h = s.headers[type];
    if (h) out.push(item('w:headerReference', { 'w:type': type, 'r:id': relId(h) }));
  }
  for (const type of ['default', 'first', 'even'] as const) {
    const f = s.footers[type];
    if (f) out.push(item('w:footerReference', { 'w:type': type, 'r:id': relId(f) }));
  }
  if (s.type) out.push(val('w:type', s.type));
  if (s.pgSz) out.push(item('w:pgSz', { 'w:w': s.pgSz.w, 'w:h': s.pgSz.h, 'w:orient': s.pgSz.orient, 'w:code': s.pgSz.code }));
  if (s.pgMar) {
    const m = s.pgMar;
    out.push(item('w:pgMar', { 'w:top': m.top, 'w:right': m.right, 'w:bottom': m.bottom, 'w:left': m.left, 'w:header': m.header, 'w:footer': m.footer, 'w:gutter': m.gutter }));
  }
  if (s.pgNumType) out.push(item('w:pgNumType', bagAttrs(s.pgNumType)));
  if (s.cols) {
    const c = s.cols;
    const body = (c.cols ?? []).map((k) => tag('w:col', { 'w:w': k.w, 'w:space': k.space })).join('');
    out.push(item('w:cols', {
      'w:num': c.num, 'w:space': c.space, 'w:equalWidth': c.equalWidth === undefined ? undefined : c.equalWidth ? '1' : '0',
      'w:sep': c.sep === undefined ? undefined : c.sep ? '1' : '0',
    }, body));
  }
  if (s.vAlign) out.push(val('w:vAlign', s.vAlign));
  if (s.titlePg !== undefined) out.push(onoff('w:titlePg', s.titlePg));
  if (s.docGrid) out.push(item('w:docGrid', bagAttrs(s.docGrid)));
  return `<w:sectPr${s.attrs ?? ''}>${assemble(SECT_ORDER, out, s.extras)}</w:sectPr>`;
}
