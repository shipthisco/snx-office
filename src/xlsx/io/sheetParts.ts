/**
 * Worksheet part reader: splits the part into the (large) <sheetData>, handled by the fast scanner,
 * and the small remainder, parsed into a tree. Modelled elements (views, cols, merges, autofilter,
 * conditional formats, validations, hyperlinks) are parsed; everything else is kept verbatim.
 */
import type { CfRule, CfValueObject, ColProps, ConditionalFormat, DataValidation, Hyperlink, SheetView } from '../model/types';
import type { Sheet } from '../model/sheet';
import { parseCellRef, parseRange, parseSqref } from '../model/refs';
import type { OpcPackage } from '../../core/zip';
import { relsPathFor, resolveTarget } from '../../core/zip';
import { at, boolAt, kid, kids, numAt, parseTree, rawOf, rootOf, rootStartTag, type XEl } from './xmlTree';
import { parseColor } from './stylesReader';
import { scanSheetData } from './sheetScanner';
import { collectText, parseRuns } from './sharedStrings';

export interface Rel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

/** Parse a .rels part. */
export function readRels(src: string | null): Rel[] {
  if (!src) return [];
  return kids(rootOf(parseTree(src)), 'Relationship').map((r) => ({
    id: at(r, 'Id') ?? '',
    type: at(r, 'Type') ?? '',
    target: at(r, 'Target') ?? '',
    external: at(r, 'TargetMode') === 'External',
  }));
}

/** Elements the writer regenerates from the model. */
export const MODELLED_SHEET_ELEMENTS = new Set([
  'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'autoFilter', 'mergeCells',
  'conditionalFormatting', 'dataValidations', 'hyperlinks',
]);

const SHEET_DATA_RE = /<(?:[\w.-]+:)?sheetData(?=[\s>/])/;

/** Parse a worksheet part into `sheet`. */
export function readSheetPart(src: string, sheet: Sheet, pkg: OpcPackage | null): void {
  const m = SHEET_DATA_RE.exec(src);
  let skeleton = src;
  if (m) {
    const start = m.index;
    const tagEnd = src.indexOf('>', start);
    let after: number;
    if (src.charCodeAt(tagEnd - 1) === 47) {
      after = tagEnd + 1;
    } else {
      const close = src.lastIndexOf('sheetData>');
      const closeLt = src.lastIndexOf('<', close);
      scanSheetData(src, tagEnd + 1, closeLt, sheet);
      after = close + 'sheetData>'.length;
    }
    skeleton = src.slice(0, start) + src.slice(after);
  }

  const root = rootOf(parseTree(skeleton));
  sheet.rootTag = rootStartTag(root);
  const rels = pkg ? readRels(pkg.text(relsPathFor(sheet.partPath))) : [];
  const relById = new Map(rels.map((r) => [r.id, r]));

  for (const el of root.children) {
    switch (el.name) {
      case 'dimension':
        break;
      case 'sheetPr': {
        const tc = parseColor(kid(el, 'tabColor'));
        if (tc) sheet.tabColor = tc;
        sheet.raw.push({ name: el.name, xml: rawOf(skeleton, el) });
        break;
      }
      case 'sheetViews':
        readView(kid(el, 'sheetView'), sheet);
        break;
      case 'sheetFormatPr':
        for (const [k, v] of Object.entries(el.attrs)) {
          if (k === 'defaultRowHeight') sheet.defaultRowHeight = +v;
          else if (k === 'defaultColWidth') sheet.defaultColWidth = +v;
          else sheet.formatPrAttrs[k] = v;
        }
        if (el.attrs['defaultColWidth'] === undefined) {
          const base = +(el.attrs['baseColWidth'] ?? 8);
          sheet.defaultColWidth = base + 0.71; // base width + cell padding (5px at 7px max digit width)
        }
        break;
      case 'cols':
        for (const c of kids(el, 'col')) readCol(c, sheet);
        break;
      case 'mergeCells':
        for (const mc of kids(el, 'mergeCell')) {
          const r = parseRange(at(mc, 'ref') ?? '');
          if (r) sheet.merges.add(r);
        }
        break;
      case 'autoFilter': {
        const raw = rawOf(skeleton, el);
        const gt = raw.indexOf('>');
        const inner = raw.endsWith('/>') && gt === raw.length - 1 ? '' : raw.slice(gt + 1, raw.lastIndexOf('</'));
        sheet.autoFilter = { ref: at(el, 'ref') ?? '', inner };
        break;
      }
      case 'conditionalFormatting':
        sheet.conditionalFormats.push(readCf(el, skeleton));
        break;
      case 'dataValidations':
        for (const [k, v] of Object.entries(el.attrs)) if (k !== 'count') sheet.dataValidationsAttrs[k] = v;
        for (const dv of kids(el, 'dataValidation')) sheet.dataValidations.push(readDv(dv, skeleton));
        break;
      case 'hyperlinks':
        for (const h of kids(el, 'hyperlink')) {
          const ref = parseRange(at(h, 'ref') ?? '');
          if (!ref) continue;
          const link: Hyperlink = { ref };
          const rId = at(h, 'id');
          if (rId) {
            link.rId = rId;
            const rel = relById.get(rId);
            if (rel) link.target = rel.target;
          }
          const loc = at(h, 'location');
          if (loc) link.location = loc;
          const display = at(h, 'display');
          if (display) link.display = display;
          const tooltip = at(h, 'tooltip');
          if (tooltip) link.tooltip = tooltip;
          sheet.hyperlinks.push(link);
        }
        break;
      case 'drawing': {
        const rId = at(el, 'id');
        const rel = rId ? relById.get(rId) : undefined;
        if (rId && rel) sheet.drawings.push({ rId, path: resolveTarget(sheet.partPath, rel.target) });
        sheet.raw.push({ name: el.name, xml: rawOf(skeleton, el) });
        break;
      }
      default:
        sheet.raw.push({ name: el.name, xml: rawOf(skeleton, el) });
    }
  }

  // Legacy comments.
  if (pkg) {
    for (const rel of rels) {
      if (!rel.type.endsWith('/comments')) continue;
      const path = resolveTarget(sheet.partPath, rel.target);
      readComments(pkg.text(path), sheet);
    }
  }
}

function readView(v: XEl | undefined, sheet: Sheet): void {
  if (!v) return;
  const view: SheetView = { frozenRows: 0, frozenCols: 0, showGridLines: true, zoom: 100, extraAttrs: {} };
  for (const [k, val] of Object.entries(v.attrs)) {
    if (k === 'showGridLines') view.showGridLines = !(val === '0' || val === 'false');
    else if (k === 'zoomScale') view.zoom = +val || 100;
    else if (k === 'rightToLeft') view.rightToLeft = val === '1' || val === 'true';
    else view.extraAttrs[k] = val;
  }
  const pane = kid(v, 'pane');
  if (pane) {
    const state = at(pane, 'state') ?? 'split';
    if (state === 'frozen' || state === 'frozenSplit') {
      view.frozenCols = numAt(pane, 'xSplit') ?? 0;
      view.frozenRows = numAt(pane, 'ySplit') ?? 0;
    } else {
      view.splitRaw = Object.entries(pane.attrs).map(([k, val]) => ` ${k}="${val}"`).join('');
    }
  }
  const sels = kids(v, 'selection');
  const sel = sels.find((s) => at(s, 'activeCell')) ?? sels[0];
  if (sel) {
    const ac = at(sel, 'activeCell');
    if (ac && parseCellRef(ac)) view.activeCell = ac;
    const sq = at(sel, 'sqref');
    if (sq) view.sqref = sq;
  }
  sheet.view = view;
}

function readCol(c: XEl, sheet: Sheet): void {
  const min = (numAt(c, 'min') ?? 1) - 1;
  const max = Math.min((numAt(c, 'max') ?? min + 1) - 1, 16383);
  const p: ColProps = {};
  const width = numAt(c, 'width');
  if (width !== undefined) p.width = width;
  if (boolAt(c, 'customWidth')) p.customWidth = true;
  if (boolAt(c, 'hidden')) p.hidden = true;
  if (boolAt(c, 'bestFit')) p.bestFit = true;
  if (boolAt(c, 'collapsed')) p.collapsed = true;
  const style = numAt(c, 'style');
  if (style) p.style = style;
  const ol = numAt(c, 'outlineLevel');
  if (ol) p.outlineLevel = ol;
  if (!Object.keys(p).length) return;
  for (let i = min; i <= max; i++) sheet.cols.replace(i, { ...p });
}

function cfvos(el: XEl | undefined): CfValueObject[] {
  return kids(el, 'cfvo').map((c) => {
    const o: CfValueObject = { type: at(c, 'type') ?? 'num' };
    const val = at(c, 'val');
    if (val !== undefined) o.val = val;
    return o;
  });
}

function readCf(el: XEl, src: string): ConditionalFormat {
  const cf: ConditionalFormat = { ranges: parseSqref(at(el, 'sqref') ?? ''), rules: [] };
  if (boolAt(el, 'pivot')) cf.pivot = true;
  for (const r of kids(el, 'cfRule')) {
    const rule: CfRule = {
      type: at(r, 'type') ?? 'expression',
      priority: numAt(r, 'priority') ?? 1,
      formulas: kids(r, 'formula').map((f) => f.text),
      raw: rawOf(src, r),
    };
    const dxf = numAt(r, 'dxfId');
    if (dxf !== undefined) rule.dxfId = dxf;
    const op = at(r, 'operator');
    if (op) rule.operator = op;
    const text = at(r, 'text');
    if (text !== undefined) rule.text = text;
    const tp = at(r, 'timePeriod');
    if (tp) rule.timePeriod = tp;
    const rank = numAt(r, 'rank');
    if (rank !== undefined) rule.rank = rank;
    if (boolAt(r, 'percent')) rule.percent = true;
    if (boolAt(r, 'bottom')) rule.bottom = true;
    const above = boolAt(r, 'aboveAverage');
    if (above !== undefined) rule.aboveAverage = above;
    if (boolAt(r, 'equalAverage')) rule.equalAverage = true;
    const sd = numAt(r, 'stdDev');
    if (sd !== undefined) rule.stdDev = sd;
    if (boolAt(r, 'stopIfTrue')) rule.stopIfTrue = true;
    const cs = kid(r, 'colorScale');
    if (cs) rule.colorScale = { cfvo: cfvos(cs), colors: kids(cs, 'color').map((c) => parseColor(c) ?? {}) };
    const db = kid(r, 'dataBar');
    if (db) {
      rule.dataBar = { cfvo: cfvos(db) };
      const c = parseColor(kid(db, 'color'));
      if (c) rule.dataBar.color = c;
      const sv = boolAt(db, 'showValue');
      if (sv !== undefined) rule.dataBar.showValue = sv;
    }
    const is = kid(r, 'iconSet');
    if (is) {
      rule.iconSet = { cfvo: cfvos(is) };
      const name = at(is, 'iconSet');
      if (name) rule.iconSet.iconSet = name;
      const sv = boolAt(is, 'showValue');
      if (sv !== undefined) rule.iconSet.showValue = sv;
      if (boolAt(is, 'reverse')) rule.iconSet.reverse = true;
    }
    cf.rules.push(rule);
  }
  return cf;
}

function readDv(el: XEl, src: string): DataValidation {
  const dv: DataValidation = { ranges: parseSqref(at(el, 'sqref') ?? ''), raw: rawOf(src, el) };
  const type = at(el, 'type');
  if (type) dv.type = type;
  const op = at(el, 'operator');
  if (op) dv.operator = op;
  const f1 = kid(el, 'formula1');
  if (f1) dv.formula1 = f1.text;
  const f2 = kid(el, 'formula2');
  if (f2) dv.formula2 = f2.text;
  if (boolAt(el, 'allowBlank')) dv.allowBlank = true;
  if (boolAt(el, 'showDropDown')) dv.showDropDown = true;
  return dv;
}

function readComments(src: string | null, sheet: Sheet): void {
  if (!src) return;
  const root = rootOf(parseTree(src));
  const authors = kids(kid(root, 'authors'), 'author').map((a) => a.text);
  for (const c of kids(kid(root, 'commentList'), 'comment')) {
    const ref = parseCellRef(at(c, 'ref') ?? '');
    if (!ref) continue;
    const textEl = kid(c, 'text');
    const raw = textEl ? rawOf(src, textEl) : '';
    const runs = raw ? parseRuns(raw) : undefined;
    const text = runs ? runs.map((r) => r.text).join('') : raw ? collectText(raw, 0, raw.length) : '';
    sheet.comments.push({
      row: ref.row,
      col: ref.col,
      author: authors[numAt(c, 'authorId') ?? 0] ?? '',
      text,
      ...(runs ? { rich: runs } : {}),
    });
  }
}
