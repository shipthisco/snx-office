/** styles.xml and theme parsing into the StyleSheet / ThemeColors model. */
import type { Alignment, Border, BorderEdge, BorderStyle, Color, Dxf, Fill, Font, Protection, ThemeColors, UnderlineStyle, Xf } from '../model/types';
import { StyleSheet } from '../model/styles';
import { DEFAULT_INDEXED, DEFAULT_THEME } from '../model/colors';
import { at, boolAt, childVal, kid, kids, numAt, parseTree, rawOf, rootOf, rootStartTag, type XEl } from './xmlTree';

export function parseColor(el: XEl | undefined): Color | undefined {
  if (!el) return undefined;
  const c: Color = {};
  const rgb = at(el, 'rgb');
  if (rgb) c.rgb = rgb.toUpperCase();
  const theme = numAt(el, 'theme');
  if (theme !== undefined) c.theme = theme;
  const indexed = numAt(el, 'indexed');
  if (indexed !== undefined) c.indexed = indexed;
  const tint = numAt(el, 'tint');
  if (tint) c.tint = tint;
  if (boolAt(el, 'auto')) c.auto = true;
  return Object.keys(c).length ? c : undefined;
}

function flag(el: XEl | undefined, name: string): boolean | undefined {
  const k = kid(el, name);
  if (!k) return undefined;
  const v = at(k, 'val');
  return v === undefined || v === '1' || v === 'true';
}

/** <font> or <rPr> element -> Font. */
export function parseFont(el: XEl): Font {
  const f: Font = {};
  const name = childVal(el, 'name') ?? childVal(el, 'rFont');
  if (name !== undefined) f.name = name;
  const sz = childVal(el, 'sz');
  if (sz !== undefined) f.sz = +sz;
  if (flag(el, 'b')) f.b = true;
  if (flag(el, 'i')) f.i = true;
  if (flag(el, 'strike')) f.strike = true;
  if (flag(el, 'outline')) f.outline = true;
  if (flag(el, 'shadow')) f.shadow = true;
  if (flag(el, 'condense')) f.condense = true;
  if (flag(el, 'extend')) f.extend = true;
  const u = kid(el, 'u');
  if (u) {
    const v = at(u, 'val') ?? 'single';
    if (v !== 'none') f.u = v as UnderlineStyle;
  }
  const va = childVal(el, 'vertAlign');
  if (va && va !== 'baseline') f.vertAlign = va as Font['vertAlign'];
  const color = parseColor(kid(el, 'color'));
  if (color) f.color = color;
  const family = childVal(el, 'family');
  if (family !== undefined) f.family = +family;
  const charset = childVal(el, 'charset');
  if (charset !== undefined) f.charset = +charset;
  const scheme = childVal(el, 'scheme');
  if (scheme) f.scheme = scheme as Font['scheme'];
  return f;
}

export function parseFill(el: XEl): Fill {
  const p = kid(el, 'patternFill');
  if (p) {
    const f: Fill = { patternType: at(p, 'patternType') ?? 'none' };
    const fg = parseColor(kid(p, 'fgColor'));
    if (fg) f.fg = fg;
    const bg = parseColor(kid(p, 'bgColor'));
    if (bg) f.bg = bg;
    return f;
  }
  const g = kid(el, 'gradientFill');
  if (g) {
    const stops = kids(g, 'stop').map((s) => ({ position: numAt(s, 'position') ?? 0, color: parseColor(kid(s, 'color')) ?? {} }));
    const gradient: NonNullable<Fill['gradient']> = { stops };
    const degree = numAt(g, 'degree');
    if (degree !== undefined) gradient.degree = degree;
    const type = at(g, 'type');
    if (type) gradient.type = type;
    return { patternType: 'gradient', gradient };
  }
  return { patternType: 'none' };
}

function parseEdge(el: XEl | undefined): BorderEdge | undefined {
  if (!el) return undefined;
  const style = at(el, 'style');
  if (!style || style === 'none') return undefined;
  const e: BorderEdge = { style: style as BorderStyle };
  const c = parseColor(kid(el, 'color'));
  if (c) e.color = c;
  return e;
}

export function parseBorder(el: XEl): Border {
  const b: Border = {};
  for (const side of ['left', 'right', 'top', 'bottom', 'diagonal'] as const) {
    const e = parseEdge(kid(el, side) ?? (side === 'left' ? kid(el, 'start') : side === 'right' ? kid(el, 'end') : undefined));
    if (e) b[side] = e;
  }
  if (boolAt(el, 'diagonalUp')) b.diagonalUp = true;
  if (boolAt(el, 'diagonalDown')) b.diagonalDown = true;
  return b;
}

export function parseAlignment(el: XEl | undefined): Alignment | undefined {
  if (!el) return undefined;
  const a: Alignment = {};
  const h = at(el, 'horizontal');
  if (h) a.horizontal = h as Alignment['horizontal'];
  const v = at(el, 'vertical');
  if (v) a.vertical = v as Alignment['vertical'];
  if (boolAt(el, 'wrapText')) a.wrapText = true;
  if (boolAt(el, 'shrinkToFit')) a.shrinkToFit = true;
  const indent = numAt(el, 'indent');
  if (indent) a.indent = indent;
  const rot = numAt(el, 'textRotation');
  if (rot) a.textRotation = rot;
  const ro = numAt(el, 'readingOrder');
  if (ro) a.readingOrder = ro;
  return Object.keys(a).length ? a : undefined;
}

function parseProtection(el: XEl | undefined): Protection | undefined {
  if (!el) return undefined;
  const p: Protection = {};
  const l = boolAt(el, 'locked');
  if (l !== undefined) p.locked = l;
  const h = boolAt(el, 'hidden');
  if (h !== undefined) p.hidden = h;
  return p;
}

function parseXf(el: XEl): Xf {
  const x: Xf = {
    numFmtId: numAt(el, 'numFmtId') ?? 0,
    fontId: numAt(el, 'fontId') ?? 0,
    fillId: numAt(el, 'fillId') ?? 0,
    borderId: numAt(el, 'borderId') ?? 0,
  };
  const xfId = numAt(el, 'xfId');
  if (xfId !== undefined) x.xfId = xfId;
  const al = parseAlignment(kid(el, 'alignment'));
  if (al) x.alignment = al;
  const pr = parseProtection(kid(el, 'protection'));
  if (pr) x.protection = pr;
  if (boolAt(el, 'quotePrefix')) x.quotePrefix = true;
  const apply: NonNullable<Xf['apply']> = {};
  for (const [attr, key] of [
    ['applyNumberFormat', 'numberFormat'], ['applyFont', 'font'], ['applyFill', 'fill'],
    ['applyBorder', 'border'], ['applyAlignment', 'alignment'], ['applyProtection', 'protection'],
  ] as const) {
    const v = boolAt(el, attr);
    if (v !== undefined) apply[key] = v;
  }
  if (Object.keys(apply).length) x.apply = apply;
  return x;
}

function parseDxf(el: XEl): Dxf {
  const d: Dxf = {};
  const font = kid(el, 'font');
  if (font) d.font = parseFont(font);
  const fill = kid(el, 'fill');
  if (fill) d.fill = parseFill(fill);
  const border = kid(el, 'border');
  if (border) d.border = parseBorder(border);
  const nf = kid(el, 'numFmt');
  if (nf) d.numFmt = { id: numAt(nf, 'numFmtId') ?? 0, code: at(nf, 'formatCode') ?? 'General' };
  const al = parseAlignment(kid(el, 'alignment'));
  if (al) d.alignment = al;
  return d;
}

const MODELLED = new Set(['numFmts', 'fonts', 'fills', 'borders', 'cellStyleXfs', 'cellXfs', 'dxfs']);

/** Parse styles.xml. Records keep their raw XML; unmodelled sections are kept verbatim. */
export function readStyles(src: string | null): StyleSheet {
  if (!src) return StyleSheet.createDefault();
  const doc = parseTree(src);
  const root = rootOf(doc);
  const s = new StyleSheet();
  s.rootTag = rootStartTag(root);
  for (const nf of kids(kid(root, 'numFmts'), 'numFmt')) {
    const id = numAt(nf, 'numFmtId');
    if (id !== undefined) s.numFmts.set(id, at(nf, 'formatCode') ?? 'General');
  }
  for (const el of kids(kid(root, 'fonts'), 'font')) s.fonts.add(parseFont(el), rawOf(src, el));
  for (const el of kids(kid(root, 'fills'), 'fill')) s.fills.add(parseFill(el), rawOf(src, el));
  for (const el of kids(kid(root, 'borders'), 'border')) s.borders.add(parseBorder(el), rawOf(src, el));
  for (const el of kids(kid(root, 'cellStyleXfs'), 'xf')) s.cellStyleXfs.add(parseXf(el), rawOf(src, el));
  for (const el of kids(kid(root, 'cellXfs'), 'xf')) s.cellXfs.add(parseXf(el), rawOf(src, el));
  for (const el of kids(kid(root, 'dxfs'), 'dxf')) s.dxfs.add(parseDxf(el), rawOf(src, el));
  for (const el of root.children) if (!MODELLED.has(el.name)) s.rawSections.set(el.name, rawOf(src, el));
  if (!s.fonts.items.length) s.fonts.add({ name: 'Calibri', sz: 11 });
  if (!s.cellXfs.items.length) s.cellXfs.add({ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 });

  const idx = kids(kid(kid(root, 'colors'), 'indexedColors'), 'rgbColor').map((c) => (at(c, 'rgb') ?? 'FF000000').slice(-6));
  if (idx.length) s.colors.indexed = [...idx, ...DEFAULT_INDEXED.slice(idx.length)];
  s.dirty = false;
  return s;
}

const THEME_SLOTS = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];

/** Parse a DrawingML theme part into the 12 Excel theme colours + fonts. */
export function readTheme(src: string | null): ThemeColors {
  if (!src) return DEFAULT_THEME;
  const root = rootOf(parseTree(src));
  const elements = kid(root, 'themeElements');
  const scheme = kid(elements, 'clrScheme');
  const colors = THEME_SLOTS.map((slot, i) => {
    const el = kid(scheme, slot);
    const c = el?.children[0];
    const v = c ? (c.name === 'sysClr' ? at(c, 'lastClr') : at(c, 'val')) : undefined;
    return v && /^[0-9a-fA-F]{6}$/.test(v) ? v.toUpperCase() : DEFAULT_THEME.colors[i]!;
  });
  const fonts = kid(elements, 'fontScheme');
  return {
    colors,
    majorFont: at(kid(kid(fonts, 'majorFont'), 'latin'), 'typeface') || DEFAULT_THEME.majorFont,
    minorFont: at(kid(kid(fonts, 'minorFont'), 'latin'), 'typeface') || DEFAULT_THEME.minorFont,
  };
}
