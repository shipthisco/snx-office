/**
 * XLSX reader: package -> Workbook. Parses workbook.xml, relationships, theme, styles and shared
 * strings up front; worksheet parts are parsed lazily (the active sheet immediately, others on first
 * access through workbook.getSheet / sheet.ensureLoaded) so large workbooks open fast.
 */
import { OpcPackage, relsPathFor, resolveTarget } from '../../core/zip';
import { Workbook } from '../model/workbook';
import { Sheet } from '../model/sheet';
import type { DefinedName, SheetState } from '../model/types';
import { at, boolAt, kid, kids, numAt, parseTree, rawOf, rootOf, rootStartTag } from './xmlTree';
import { readRels, readSheetPart } from './sheetParts';
import { readStyles, readTheme } from './stylesReader';
import { readSharedStrings } from './sharedStrings';

export interface ReadOptions {
  /** Parse non-active sheets on first access (default true). */
  lazy?: boolean;
}

/** Relationship type suffix (".../worksheet" -> "worksheet"), tolerant of strict-OOXML namespaces. */
function relKind(type: string): string {
  return type.slice(type.lastIndexOf('/') + 1);
}

export function readXlsx(data: ArrayBuffer | Uint8Array | OpcPackage, opts: ReadOptions = {}): Workbook {
  const pkg = data instanceof OpcPackage ? data : OpcPackage.read(data);
  const rootRels = readRels(pkg.text('_rels/.rels'));
  const office = rootRels.find((r) => relKind(r.type) === 'officeDocument');
  const wbPath = office ? resolveTarget('', office.target) : 'xl/workbook.xml';
  const wbSrc = pkg.text(wbPath);
  if (!wbSrc) throw new Error('Not a spreadsheet: workbook part is missing.');
  const wbRels = readRels(pkg.text(relsPathFor(wbPath)));
  const target = (kind: string): string | null => {
    const r = wbRels.find((x) => relKind(x.type) === kind);
    return r ? resolveTarget(wbPath, r.target) : null;
  };

  const themePath = target('theme');
  const stylesPath = target('styles');
  const sstPath = target('sharedStrings');
  const styles = readStyles(stylesPath ? pkg.text(stylesPath) : null);
  const wb = new Workbook(styles);
  wb.pkg = pkg;
  wb.workbookPath = wbPath;
  wb.theme = readTheme(themePath ? pkg.text(themePath) : null);
  styles.colors.theme = wb.theme;
  const sst = sstPath ? pkg.text(sstPath) : null;
  if (sst) readSharedStrings(sst, wb.strings);

  const root = rootOf(parseTree(wbSrc));
  wb.rootTag = rootStartTag(root);
  for (const el of root.children) {
    if (el.name === 'sheets' || el.name === 'definedNames') continue;
    wb.raw.push({ name: el.name, xml: rawOf(wbSrc, el) });
  }
  wb.date1904 = !!boolAt(kid(root, 'workbookPr'), 'date1904');
  wb.fullCalcOnLoad = !!boolAt(kid(root, 'calcPr'), 'fullCalcOnLoad');
  const view = kid(kid(root, 'bookViews'), 'workbookView');
  const relById = new Map(wbRels.map((r) => [r.id, r]));

  for (const s of kids(kid(root, 'sheets'), 'sheet')) {
    const sheet = new Sheet(at(s, 'name') ?? `Sheet${wb.sheets.length + 1}`, wb);
    sheet.sheetId = numAt(s, 'sheetId') ?? wb.sheets.length + 1;
    sheet.state = (at(s, 'state') as SheetState | undefined) ?? 'visible';
    sheet.rId = at(s, 'id') ?? '';
    const rel = relById.get(sheet.rId);
    if (rel) sheet.partPath = resolveTarget(wbPath, rel.target);
    const kind = rel ? relKind(rel.type) : 'worksheet';
    if (kind === 'chartsheet' || kind === 'dialogsheet' || kind === 'macrosheet') sheet.kind = kind;
    if (sheet.kind === 'worksheet' && sheet.partPath) {
      const path = sheet.partPath;
      sheet.setLoader(() => {
        const src = pkg.text(path);
        if (src) readSheetPart(src, sheet, pkg);
      });
    }
    wb.sheets.push(sheet);
  }
  if (!wb.sheets.length) wb.addSheet('Sheet1');

  for (const d of kids(kid(root, 'definedNames'), 'definedName')) {
    const name: DefinedName = { name: at(d, 'name') ?? '', ref: d.text };
    const local = numAt(d, 'localSheetId');
    if (local !== undefined) name.localSheetId = local;
    if (boolAt(d, 'hidden')) name.hidden = true;
    const extra: Record<string, string> = {};
    for (const [k, v] of Object.entries(d.attrs)) if (k !== 'name' && k !== 'localSheetId' && k !== 'hidden') extra[k] = v;
    if (Object.keys(extra).length) name.extraAttrs = extra;
    wb.definedNames.push(name);
  }

  wb.activeSheet = Math.min(numAt(view, 'activeTab') ?? 0, wb.sheets.length - 1);
  if (opts.lazy === false) wb.loadAll();
  else wb.sheets[wb.activeSheet]?.ensureLoaded();
  wb.structureDirty = false;
  return wb;
}
