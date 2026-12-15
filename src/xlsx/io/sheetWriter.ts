/**
 * Sheet -> worksheet XML. Modelled elements are generated; preserved raw elements are re-emitted in
 * schema order around them. sheetData is produced by a tight loop over the packed cell store.
 */
import type { CfRule, ColProps, DataValidation, RowProps } from '../model/types';
import type { Sheet } from '../model/sheet';
import { T_BLANK, T_BOOL, T_ERR, T_NUM, T_STR } from '../model/cellStore';
import { ERROR_CODES } from '../model/sheet';
import { addFuturePrefixes, cellRef, colName, formatRange, formatSqref } from '../model/refs';
import { attrs, escapeText, setRawAttr } from './xmlTree';
import { colorXml } from './stylesWriter';

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

const ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection',
  'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells',
  'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
  'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing',
  'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts',
  'extLst',
];
const RANK = new Map(ORDER.map((n, i) => [n, i]));

export interface SheetWriteResult {
  xml: string;
  /** External hyperlink relationships that must be added to the sheet's .rels. */
  newRels: { id: string; target: string }[];
}

/** Write a worksheet. `usedRelIds` = ids already present in the sheet's .rels (to mint new ones). */
export function writeSheet(sheet: Sheet, usedRelIds: Set<string> = new Set(), active = false): SheetWriteResult {
  const gen = new Map<string, string>();
  const newRels: SheetWriteResult['newRels'] = [];
  const used = sheet.usedRange();
  gen.set('dimension', `<dimension ref="${used ? formatRange(used) : 'A1'}"/>`);
  gen.set('sheetViews', viewXml(sheet, active));
  const pr = sheetPrXml(sheet);
  if (pr) gen.set('sheetPr', pr);
  gen.set('sheetFormatPr', formatPrXml(sheet));
  const cols = colsXml(sheet);
  if (cols) gen.set('cols', cols);
  gen.set('sheetData', sheetDataXml(sheet));
  if (sheet.autoFilter?.ref) {
    const af = sheet.autoFilter;
    gen.set('autoFilter', af.inner ? `<autoFilter ref="${af.ref}">${af.inner}</autoFilter>` : `<autoFilter ref="${af.ref}"/>`);
  }
  if (sheet.merges.size) {
    gen.set('mergeCells', `<mergeCells count="${sheet.merges.size}">` + sheet.merges.all.map((m) => `<mergeCell ref="${formatRange(m)}"/>`).join('') + '</mergeCells>');
  }
  if (sheet.conditionalFormats.length) {
    gen.set(
      'conditionalFormatting',
      sheet.conditionalFormats
        .filter((cf) => cf.ranges.length && cf.rules.length)
        .map((cf) => `<conditionalFormatting${attrs({ pivot: cf.pivot ? '1' : undefined, sqref: formatSqref(cf.ranges) })}>${cf.rules.map(cfRuleXml).join('')}</conditionalFormatting>`)
        .join('')
    );
  }
  if (sheet.dataValidations.length) {
    gen.set('dataValidations', `<dataValidations${attrs({ ...sheet.dataValidationsAttrs, count: sheet.dataValidations.length })}>` + sheet.dataValidations.map(dvXml).join('') + '</dataValidations>');
  }
  if (sheet.hyperlinks.length) {
    let s = '<hyperlinks>';
    for (const h of sheet.hyperlinks) {
      let rId = h.rId;
      if (!rId && h.target) {
        let k = usedRelIds.size + 1;
        while (usedRelIds.has('rId' + k)) k++;
        rId = 'rId' + k;
        usedRelIds.add(rId);
        newRels.push({ id: rId, target: h.target });
        h.rId = rId;
      }
      s += `<hyperlink${attrs({ ref: formatRange(h.ref), 'r:id': rId, location: h.location, display: h.display, tooltip: h.tooltip })}/>`;
    }
    gen.set('hyperlinks', s + '</hyperlinks>');
  }

  // Merge generated and raw elements by schema rank (unknown raw elements keep their relative spot).
  const items: { rank: number; seq: number; xml: string }[] = [];
  let seq = 0;
  for (const [name, xml] of gen) if (xml) items.push({ rank: RANK.get(name) ?? 999, seq: seq++, xml });
  let lastRank = -1;
  for (const r of sheet.raw) {
    if (gen.has(r.name)) continue;
    const rk = RANK.get(r.name);
    lastRank = rk ?? lastRank + 0.001;
    items.push({ rank: lastRank, seq: seq++, xml: r.xml });
  }
  items.sort((a, b) => a.rank - b.rank || a.seq - b.seq);
  const root = sheet.rootTag || '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
  const rootName = /^<([^\s>]+)/.exec(root)![1]!;
  let out = XML_HEADER + root;
  for (const it of items) out += it.xml;
  return { xml: out + `</${rootName}>`, newRels };
}

/** sheetPr: the original element with its tabColor replaced from the model (or a new one). */
function sheetPrXml(sheet: Sheet): string {
  const raw = sheet.raw.find((r) => r.name === 'sheetPr')?.xml;
  const tab = sheet.tabColor ? colorXml('tabColor', sheet.tabColor) : '';
  if (!raw) return tab ? `<sheetPr>${tab}</sheetPr>` : '';
  const without = raw.replace(/<(?:\w+:)?tabColor\b[^>]*\/>/, '');
  if (!tab) return without;
  if (/\/>$/.test(without) && without.indexOf('>') === without.length - 1) return without.slice(0, -2) + `>${tab}</sheetPr>`;
  const gt = without.indexOf('>');
  return without.slice(0, gt + 1) + tab + without.slice(gt + 1);
}

function viewXml(sheet: Sheet, active: boolean): string {
  const v = sheet.view;
  const a: Record<string, string | number | undefined> = { ...v.extraAttrs };
  delete a['tabSelected'];
  if (active) a['tabSelected'] = '1';
  if (!v.showGridLines) a['showGridLines'] = '0';
  if (v.rightToLeft) a['rightToLeft'] = '1';
  if (v.zoom !== 100) a['zoomScale'] = v.zoom;
  if (a['workbookViewId'] === undefined) a['workbookViewId'] = 0;
  let inner = '';
  let pane: string | undefined;
  if (v.frozenRows > 0 || v.frozenCols > 0) {
    pane = v.frozenRows && v.frozenCols ? 'bottomRight' : v.frozenRows ? 'bottomLeft' : 'topRight';
    inner += `<pane${attrs({
      xSplit: v.frozenCols || undefined, ySplit: v.frozenRows || undefined,
      topLeftCell: cellRef(v.frozenRows, v.frozenCols), activePane: pane, state: 'frozen',
    })}/>`;
  } else if (v.splitRaw) {
    inner += `<pane${v.splitRaw}/>`;
    pane = /activePane="([^"]+)"/.exec(v.splitRaw)?.[1];
  }
  if (v.activeCell || pane) {
    inner += `<selection${attrs({ pane, activeCell: v.activeCell, sqref: v.sqref ?? v.activeCell })}/>`;
  }
  return `<sheetViews><sheetView${attrs(a)}${inner ? `>${inner}</sheetView>` : '/>'}</sheetViews>`;
}

function formatPrXml(sheet: Sheet): string {
  const a: Record<string, string | number> = { ...sheet.formatPrAttrs };
  const base = +(a['baseColWidth'] ?? 8);
  if (Math.abs(sheet.defaultColWidth - (base + 0.71)) > 1e-6) a['defaultColWidth'] = sheet.defaultColWidth;
  a['defaultRowHeight'] = sheet.defaultRowHeight;
  return `<sheetFormatPr${attrs(a)}/>`;
}

function colKey(p: ColProps): string {
  return `${p.width}|${p.customWidth}|${p.hidden}|${p.style}|${p.outlineLevel}|${p.collapsed}|${p.bestFit}`;
}

function colsXml(sheet: Sheet): string {
  const idx = sheet.cols.indices();
  if (!idx.length) return '';
  let s = '<cols>';
  let i = 0;
  while (i < idx.length) {
    const min = idx[i]!;
    const p = sheet.cols.get(min)!;
    const key = colKey(p);
    let max = min;
    while (i + 1 < idx.length && idx[i + 1] === max + 1 && colKey(sheet.cols.get(idx[i + 1]!)!) === key) {
      max++;
      i++;
    }
    i++;
    s += `<col${attrs({
      min: min + 1, max: max + 1, width: p.width ?? sheet.defaultColWidth, style: p.style,
      hidden: p.hidden ? '1' : undefined, bestFit: p.bestFit ? '1' : undefined,
      customWidth: p.customWidth ? '1' : undefined, outlineLevel: p.outlineLevel, collapsed: p.collapsed ? '1' : undefined,
    })}/>`;
  }
  return s + '</cols>';
}

function rowOpen(r: number, p: RowProps | undefined): string {
  if (!p) return `<row r="${r + 1}">`;
  return `<row${attrs({
    r: r + 1, s: p.customFormat ? p.s : undefined, customFormat: p.customFormat ? '1' : undefined, ht: p.ht,
    hidden: p.hidden ? '1' : undefined, customHeight: p.customHeight ? '1' : undefined,
    outlineLevel: p.outlineLevel, collapsed: p.collapsed ? '1' : undefined,
  })}>`;
}

function sheetDataXml(sheet: Sheet): string {
  const store = sheet.cells;
  const strings = sheet.ctx.strings;
  const colNames: string[] = [];
  for (let c = 0; c <= store.maxCol; c++) colNames.push(colName(c));
  const intact = sheet.sharedGroups.map((g, gi) => {
    const fid = store.formulaId(g.row, g.col);
    return fid > 0 && sheet.formulas[fid - 1]?.group === gi;
  });
  const propRows = sheet.rows.indices();
  let pi = 0;
  let out = '<sheetData>';
  let open = false;

  const flushPropRowsBefore = (r: number): void => {
    while (pi < propRows.length && propRows[pi]! < r) {
      const pr = propRows[pi++]!;
      out += rowOpen(pr, sheet.rows.get(pr)).slice(0, -1) + '/>';
    }
    if (pi < propRows.length && propRows[pi] === r) pi++;
  };

  store.forEachRowMajor(
    (r, c, b, i) => {
      const t = b.t[i]!;
      const s = b.s ? b.s[i]! : 0;
      const fid = b.f ? b.f[i]! : 0;
      let cell = '<c r="' + colNames[c] + (r + 1) + '"';
      if (s) cell += ' s="' + s + '"';
      const extra = sheet.cellAttrs.size ? sheet.cellAttrs.get(r * 16384 + c) : undefined;
      let f = '';
      if (fid !== 0) {
        if (fid > 0) {
          const rec = sheet.formulas[fid - 1]!;
          const text = escapeText(addFuturePrefixes(rec.text));
          if (rec.group !== undefined && intact[rec.group]) {
            f = `<f t="shared" ref="${formatRange(sheet.sharedGroups[rec.group]!.ref)}" si="${rec.group}">${text}</f>`;
          } else if (rec.kind) {
            f = `<f${attrs({ t: rec.kind, ref: rec.ref, ...(rec.attrs ?? {}) })}>${text}</f>`;
          } else {
            f = rec.attrs ? `<f${attrs(rec.attrs)}>${text}</f>` : `<f>${text}</f>`;
          }
        } else {
          const gi = -fid - 1;
          f = intact[gi] ? `<f t="shared" si="${gi}"/>` : `<f>${escapeText(addFuturePrefixes(sheet.getFormula(r, c) ?? ''))}</f>`;
        }
      }
      const n = b.n[i]!;
      switch (t) {
        case T_NUM:
          cell += (extra ?? '') + '>' + f + '<v>' + n + '</v></c>';
          break;
        case T_STR:
          if (f) cell += ' t="str"' + (extra ?? '') + '>' + f + '<v>' + escapeText(strings.get(n)) + '</v></c>';
          else cell += ' t="s"' + (extra ?? '') + '><v>' + n + '</v></c>';
          break;
        case T_BOOL:
          cell += ' t="b"' + (extra ?? '') + '>' + f + '<v>' + n + '</v></c>';
          break;
        case T_ERR: {
          const code = ERROR_CODES[n] ?? '#VALUE!';
          // #CIRC! is internal (not an ST_CellError): Excel stores 0 for a circular formula
          if (code === '#CIRC!') cell += (extra ?? '') + '>' + f + '<v>0</v></c>';
          else cell += ' t="e"' + (extra ?? '') + '>' + f + '<v>' + escapeText(code) + '</v></c>';
          break;
        }
        case T_BLANK:
        default:
          cell += (extra ?? '') + (f ? '>' + f + '</c>' : '/>');
      }
      out += cell;
    },
    (r) => {
      if (open) out += '</row>';
      flushPropRowsBefore(r);
      out += rowOpen(r, sheet.rows.get(r));
      open = true;
    }
  );
  if (open) out += '</row>';
  flushPropRowsBefore(Infinity);
  return out + '</sheetData>';
}

function cfRuleXml(r: CfRule): string {
  if (r.raw) return setRawAttr(r.raw, 'priority', String(r.priority));
  let inner = r.formulas.map((f) => `<formula>${escapeText(f)}</formula>`).join('');
  const vos = (list: { type: string; val?: string }[]): string => list.map((v) => `<cfvo${attrs({ type: v.type, val: v.val })}/>`).join('');
  if (r.colorScale) inner += `<colorScale>${vos(r.colorScale.cfvo)}${r.colorScale.colors.map((c) => colorXml('color', c)).join('')}</colorScale>`;
  if (r.dataBar) inner += `<dataBar${attrs({ showValue: r.dataBar.showValue === false ? '0' : undefined })}>${vos(r.dataBar.cfvo)}${colorXml('color', r.dataBar.color)}</dataBar>`;
  if (r.iconSet) inner += `<iconSet${attrs({ iconSet: r.iconSet.iconSet, showValue: r.iconSet.showValue === false ? '0' : undefined, reverse: r.iconSet.reverse ? '1' : undefined })}>${vos(r.iconSet.cfvo)}</iconSet>`;
  const head = attrs({
    type: r.type, dxfId: r.dxfId, priority: r.priority, stopIfTrue: r.stopIfTrue ? '1' : undefined,
    aboveAverage: r.aboveAverage === false ? '0' : undefined, percent: r.percent ? '1' : undefined,
    bottom: r.bottom ? '1' : undefined, operator: r.operator, text: r.text, timePeriod: r.timePeriod, rank: r.rank,
    stdDev: r.stdDev, equalAverage: r.equalAverage ? '1' : undefined,
  });
  return inner ? `<cfRule${head}>${inner}</cfRule>` : `<cfRule${head}/>`;
}

function dvXml(dv: DataValidation): string {
  const sqref = formatSqref(dv.ranges);
  if (dv.raw) return setRawAttr(dv.raw, 'sqref', sqref);
  let inner = '';
  if (dv.formula1 !== undefined) inner += `<formula1>${escapeText(dv.formula1)}</formula1>`;
  if (dv.formula2 !== undefined) inner += `<formula2>${escapeText(dv.formula2)}</formula2>`;
  const head = attrs({
    type: dv.type, operator: dv.operator, allowBlank: dv.allowBlank ? '1' : undefined,
    showDropDown: dv.showDropDown ? '1' : undefined, sqref,
  });
  return inner ? `<dataValidation${head}>${inner}</dataValidation>` : `<dataValidation${head}/>`;
}
