/** Parsing of w:rPr, w:pPr, w:tblPr, w:trPr, w:tcPr, w:sectPr into typed props (unknown children kept raw). */
import type {
  AttrBag, Border, CellBorders, CellMargins, CellProps, ColorVal, Fonts, Indent, ParaBorders, ParaProps, RawChild,
  RowProps, RunProps, Section, Shading, Spacing, TabStop, TableBorders, TableLook, TableProps, Width,
} from '../model/types';
import { parseIntOr, parseOnOff } from '../model/units';
import { kids, rawAttrsOf, rawOf, type XEl } from './xml-scan';

const v = (el: XEl, name = 'w:val'): string | undefined => el.attrs[name];
const num = (el: XEl, name = 'w:val'): number | undefined => parseIntOr(el.attrs[name]);
const onoff = (el: XEl): boolean => parseOnOff(el.attrs['w:val']);

function raw(src: string, el: XEl): RawChild {
  return { name: el.name, xml: rawOf(src, el) };
}

function pushExtra<T extends { extras?: RawChild[] }>(o: T, r: RawChild): void {
  (o.extras ??= []).push(r);
}

export function readBorder(el: XEl): Border {
  const b: Border = { val: v(el) ?? 'nil' };
  const sz = num(el, 'w:sz');
  if (sz != null) b.sz = sz;
  const space = num(el, 'w:space');
  if (space != null) b.space = space;
  if (el.attrs['w:color'] != null) b.color = el.attrs['w:color'];
  if (el.attrs['w:themeColor'] != null) b.themeColor = el.attrs['w:themeColor'];
  if (el.attrs['w:themeTint'] != null) b.themeTint = el.attrs['w:themeTint'];
  if (el.attrs['w:themeShade'] != null) b.themeShade = el.attrs['w:themeShade'];
  if (el.attrs['w:shadow'] != null) b.shadow = parseOnOff(el.attrs['w:shadow']);
  if (el.attrs['w:frame'] != null) b.frame = parseOnOff(el.attrs['w:frame']);
  return b;
}

export function readShading(el: XEl): Shading {
  const s: Shading = {};
  for (const k of ['val', 'color', 'fill', 'themeColor', 'themeTint', 'themeShade', 'themeFill', 'themeFillTint', 'themeFillShade'] as const) {
    const a = el.attrs['w:' + k];
    if (a != null) s[k] = a;
  }
  return s;
}

function readColor(el: XEl): ColorVal {
  const c: ColorVal = {};
  if (el.attrs['w:val'] != null) c.val = el.attrs['w:val'];
  if (el.attrs['w:themeColor'] != null) c.themeColor = el.attrs['w:themeColor'];
  if (el.attrs['w:themeTint'] != null) c.themeTint = el.attrs['w:themeTint'];
  if (el.attrs['w:themeShade'] != null) c.themeShade = el.attrs['w:themeShade'];
  return c;
}

function readFonts(el: XEl): Fonts {
  const f: Fonts = {};
  for (const k of ['ascii', 'hAnsi', 'eastAsia', 'cs', 'asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme', 'hint'] as const) {
    const a = el.attrs['w:' + k];
    if (a != null) f[k] = a;
  }
  return f;
}

export function readWidth(el: XEl): Width {
  const t = el.attrs['w:type'] ?? 'dxa';
  const wRaw = el.attrs['w:w'] ?? '0';
  // pct may be "50%" (strict / newer) or fiftieths of a percent.
  const w = wRaw.endsWith('%') ? Math.round(parseFloat(wRaw) * 50) : parseInt(wRaw, 10) || 0;
  return { w, type: t };
}

function bag(el: XEl): AttrBag {
  return { ...el.attrs };
}

const RUN_TOGGLES = new Set(['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof', 'vanish', 'webHidden', 'rtl', 'cs']);

export function readRunProps(src: string, el: XEl): RunProps {
  const r: RunProps = {};
  const rec = r as Record<string, unknown>;
  for (const c of kids(el)) {
    const local = c.name.startsWith('w:') ? c.name.slice(2) : '';
    if (RUN_TOGGLES.has(local)) {
      rec[local] = onoff(c);
      continue;
    }
    switch (c.name) {
      case 'w:rStyle':
        r.rStyle = v(c);
        break;
      case 'w:rFonts':
        r.rFonts = readFonts(c);
        break;
      case 'w:color':
        r.color = readColor(c);
        break;
      case 'w:spacing':
        r.spacing = num(c);
        break;
      case 'w:w':
        r.w = num(c);
        break;
      case 'w:kern':
        r.kern = num(c);
        break;
      case 'w:position':
        r.position = num(c);
        break;
      case 'w:sz':
        r.sz = num(c);
        break;
      case 'w:szCs':
        r.szCs = num(c);
        break;
      case 'w:highlight':
        r.highlight = v(c);
        break;
      case 'w:u': {
        r.u = { val: v(c) ?? 'single' };
        if (c.attrs['w:color'] != null) r.u.color = c.attrs['w:color'];
        if (c.attrs['w:themeColor'] != null) r.u.themeColor = c.attrs['w:themeColor'];
        break;
      }
      case 'w:bdr':
        r.bdr = readBorder(c);
        break;
      case 'w:shd':
        r.shd = readShading(c);
        break;
      case 'w:vertAlign':
        r.vertAlign = (v(c) as RunProps['vertAlign']) ?? 'baseline';
        break;
      case 'w:lang': {
        r.lang = {};
        if (c.attrs['w:val'] != null) r.lang.val = c.attrs['w:val'];
        if (c.attrs['w:eastAsia'] != null) r.lang.eastAsia = c.attrs['w:eastAsia'];
        if (c.attrs['w:bidi'] != null) r.lang.bidi = c.attrs['w:bidi'];
        break;
      }
      default:
        pushExtra(r, raw(src, c));
    }
  }
  return r;
}

function readTabs(el: XEl): TabStop[] {
  return kids(el)
    .filter((t) => t.name === 'w:tab')
    .map((t) => {
      const ts: TabStop = { val: v(t) ?? 'left', pos: num(t, 'w:pos') ?? 0 };
      if (t.attrs['w:leader'] != null) ts.leader = t.attrs['w:leader'];
      return ts;
    });
}

function readInd(el: XEl): Indent {
  const ind: Indent = {};
  for (const k of ['left', 'right', 'start', 'end', 'firstLine', 'hanging', 'leftChars', 'rightChars', 'firstLineChars', 'hangingChars'] as const) {
    const a = num(el, 'w:' + k);
    if (a != null) ind[k] = a;
  }
  return ind;
}

function readSpacing(el: XEl): Spacing {
  const s: Spacing = {};
  for (const k of ['before', 'after', 'line', 'beforeLines', 'afterLines'] as const) {
    const a = num(el, 'w:' + k);
    if (a != null) s[k] = a;
  }
  if (el.attrs['w:lineRule'] != null) s.lineRule = el.attrs['w:lineRule'] as Spacing['lineRule'];
  if (el.attrs['w:beforeAutospacing'] != null) s.beforeAutospacing = parseOnOff(el.attrs['w:beforeAutospacing']);
  if (el.attrs['w:afterAutospacing'] != null) s.afterAutospacing = parseOnOff(el.attrs['w:afterAutospacing']);
  return s;
}

function readBorders<T extends object>(el: XEl): T {
  const out: Record<string, Border> = {};
  for (const c of kids(el)) {
    let k = c.name.slice(2);
    if (k === 'start') k = 'left';
    else if (k === 'end') k = 'right';
    out[k] = readBorder(c);
  }
  return out as T;
}

/** Read pPr. Returns props and the sectPr element if present (the caller parses it with section context). */
export function readParaProps(src: string, el: XEl): { props: ParaProps; sectPr?: XEl } {
  const p: ParaProps = {};
  let sectPr: XEl | undefined;
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:pStyle':
        p.styleId = v(c);
        break;
      case 'w:keepNext':
        p.keepNext = onoff(c);
        break;
      case 'w:keepLines':
        p.keepLines = onoff(c);
        break;
      case 'w:pageBreakBefore':
        p.pageBreakBefore = onoff(c);
        break;
      case 'w:widowControl':
        p.widowControl = onoff(c);
        break;
      case 'w:suppressLineNumbers':
        p.suppressLineNumbers = onoff(c);
        break;
      case 'w:bidi':
        p.bidi = onoff(c);
        break;
      case 'w:contextualSpacing':
        p.contextualSpacing = onoff(c);
        break;
      case 'w:numPr': {
        const np: ParaProps['numPr'] = {};
        for (const n of kids(c)) {
          if (n.name === 'w:numId') np.numId = num(n);
          else if (n.name === 'w:ilvl') np.ilvl = num(n);
        }
        p.numPr = np;
        break;
      }
      case 'w:pBdr':
        p.borders = readBorders<ParaBorders>(c);
        break;
      case 'w:shd':
        p.shd = readShading(c);
        break;
      case 'w:tabs':
        p.tabs = readTabs(c);
        break;
      case 'w:spacing':
        p.spacing = readSpacing(c);
        break;
      case 'w:ind':
        p.ind = readInd(c);
        break;
      case 'w:jc':
        p.jc = v(c);
        break;
      case 'w:textAlignment':
        p.textAlignment = v(c);
        break;
      case 'w:outlineLvl':
        p.outlineLvl = num(c);
        break;
      case 'w:rPr':
        p.rPr = readRunProps(src, c);
        break;
      case 'w:sectPr':
        sectPr = c;
        break;
      default:
        pushExtra(p, raw(src, c));
    }
  }
  return { props: p, sectPr };
}

function readCellMargins(el: XEl): CellMargins {
  const m: CellMargins = {};
  for (const c of kids(el)) {
    let k = c.name.slice(2);
    if (k === 'start') k = 'left';
    else if (k === 'end') k = 'right';
    if (k === 'top' || k === 'left' || k === 'bottom' || k === 'right') m[k] = readWidth(c);
  }
  return m;
}

function readLook(el: XEl): TableLook {
  const l: TableLook = {};
  for (const k of ['firstRow', 'lastRow', 'firstColumn', 'lastColumn', 'noHBand', 'noVBand'] as const) {
    const a = el.attrs['w:' + k];
    if (a != null) l[k] = parseOnOff(a);
  }
  if (el.attrs['w:val'] != null) l.val = el.attrs['w:val'];
  // Hex bitmask form only (older files): derive flags.
  if (l.val && l.firstRow === undefined) {
    const n = parseInt(l.val, 16);
    l.firstRow = !!(n & 0x20);
    l.lastRow = !!(n & 0x40);
    l.firstColumn = !!(n & 0x80);
    l.lastColumn = !!(n & 0x100);
    l.noHBand = !!(n & 0x200);
    l.noVBand = !!(n & 0x400);
  }
  return l;
}

export function readTableProps(src: string, el: XEl): TableProps {
  const t: TableProps = {};
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:tblStyle':
        t.style = v(c);
        break;
      case 'w:tblW':
        t.w = readWidth(c);
        break;
      case 'w:jc':
        t.jc = v(c);
        break;
      case 'w:tblCellSpacing':
        t.cellSpacing = readWidth(c);
        break;
      case 'w:tblInd':
        t.ind = readWidth(c);
        break;
      case 'w:tblBorders':
        t.borders = readBorders<TableBorders>(c);
        break;
      case 'w:shd':
        t.shd = readShading(c);
        break;
      case 'w:tblLayout':
        t.layout = (c.attrs['w:type'] as TableProps['layout']) ?? 'autofit';
        break;
      case 'w:tblCellMar':
        t.cellMar = readCellMargins(c);
        break;
      case 'w:tblLook':
        t.look = readLook(c);
        break;
      default:
        pushExtra(t, raw(src, c));
    }
  }
  return t;
}

export function readRowProps(src: string, el: XEl): RowProps {
  const r: RowProps = {};
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:gridBefore':
        r.gridBefore = num(c);
        break;
      case 'w:gridAfter':
        r.gridAfter = num(c);
        break;
      case 'w:wBefore':
        r.wBefore = readWidth(c);
        break;
      case 'w:wAfter':
        r.wAfter = readWidth(c);
        break;
      case 'w:cantSplit':
        r.cantSplit = onoff(c);
        break;
      case 'w:trHeight':
        r.height = { val: num(c) ?? 0 };
        if (c.attrs['w:hRule']) r.height.rule = c.attrs['w:hRule'] as 'auto' | 'exact' | 'atLeast';
        break;
      case 'w:tblHeader':
        r.header = onoff(c);
        break;
      case 'w:tblCellSpacing':
        r.cellSpacing = readWidth(c);
        break;
      case 'w:jc':
        r.jc = v(c);
        break;
      case 'w:hidden':
        r.hidden = onoff(c);
        break;
      default:
        pushExtra(r, raw(src, c));
    }
  }
  return r;
}

export function readCellProps(src: string, el: XEl): CellProps {
  const t: CellProps = {};
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:tcW':
        t.w = readWidth(c);
        break;
      case 'w:gridSpan':
        t.gridSpan = num(c);
        break;
      case 'w:hMerge':
        t.hMerge = v(c) === 'restart' ? 'restart' : 'continue';
        break;
      case 'w:vMerge':
        t.vMerge = v(c) === 'restart' ? 'restart' : 'continue';
        break;
      case 'w:tcBorders':
        t.borders = readBorders<CellBorders>(c);
        break;
      case 'w:shd':
        t.shd = readShading(c);
        break;
      case 'w:noWrap':
        t.noWrap = onoff(c);
        break;
      case 'w:tcMar':
        t.mar = readCellMargins(c);
        break;
      case 'w:textDirection':
        t.textDirection = v(c);
        break;
      case 'w:tcFitText':
        t.fitText = onoff(c);
        break;
      case 'w:vAlign':
        t.vAlign = v(c) as CellProps['vAlign'];
        break;
      case 'w:hideMark':
        t.hideMark = onoff(c);
        break;
      default:
        pushExtra(t, raw(src, c));
    }
  }
  return t;
}

/** Read sectPr. `target(rId)` resolves header/footer relationship ids to part paths. */
export function readSection(src: string, el: XEl, target: (rId: string) => string | undefined): Section {
  const s: Section = { headers: {}, footers: {} };
  const attrs = rawAttrsOf(src, el);
  if (attrs) s.attrs = attrs;
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:headerReference':
      case 'w:footerReference': {
        const type = (c.attrs['w:type'] ?? 'default') as 'default' | 'first' | 'even';
        const path = target(c.attrs['r:id'] ?? '');
        if (path) (c.name === 'w:headerReference' ? s.headers : s.footers)[type] = path;
        break;
      }
      case 'w:type':
        s.type = v(c);
        break;
      case 'w:pgSz': {
        s.pgSz = { w: num(c, 'w:w') ?? 12240, h: num(c, 'w:h') ?? 15840 };
        if (c.attrs['w:orient']) s.pgSz.orient = c.attrs['w:orient'] as 'portrait' | 'landscape';
        const code = num(c, 'w:code');
        if (code != null) s.pgSz.code = code;
        break;
      }
      case 'w:pgMar': {
        s.pgMar = {
          top: num(c, 'w:top') ?? 1440,
          right: num(c, 'w:right') ?? num(c, 'w:end') ?? 1440,
          bottom: num(c, 'w:bottom') ?? 1440,
          left: num(c, 'w:left') ?? num(c, 'w:start') ?? 1440,
        };
        const h = num(c, 'w:header');
        const f = num(c, 'w:footer');
        const g = num(c, 'w:gutter');
        if (h != null) s.pgMar.header = h;
        if (f != null) s.pgMar.footer = f;
        if (g != null) s.pgMar.gutter = g;
        break;
      }
      case 'w:cols': {
        s.cols = {};
        const n = num(c, 'w:num');
        if (n != null) s.cols.num = n;
        const sp = num(c, 'w:space');
        if (sp != null) s.cols.space = sp;
        if (c.attrs['w:equalWidth'] != null) s.cols.equalWidth = parseOnOff(c.attrs['w:equalWidth']);
        if (c.attrs['w:sep'] != null) s.cols.sep = parseOnOff(c.attrs['w:sep']);
        const cols = kids(c).filter((k) => k.name === 'w:col');
        if (cols.length) s.cols.cols = cols.map((k) => ({ w: num(k, 'w:w') ?? 0, space: num(k, 'w:space') }));
        break;
      }
      case 'w:titlePg':
        s.titlePg = onoff(c);
        break;
      case 'w:pgNumType':
        s.pgNumType = bag(c);
        break;
      case 'w:docGrid':
        s.docGrid = bag(c);
        break;
      case 'w:vAlign':
        s.vAlign = v(c);
        break;
      default:
        (s.extras ??= []).push(raw(src, c));
    }
  }
  return s;
}
