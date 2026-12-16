/**
 * Workbook -> XLSX bytes. Starts from the original package and replaces only the parts it owns
 * (workbook.xml, edited worksheets, sharedStrings, styles, their rels and content types); charts,
 * drawings, themes, printer settings, custom XML, VBA etc. are carried over untouched. Unedited
 * worksheets are copied verbatim. calcChain is dropped when any sheet was rewritten.
 */
import { OpcPackage, relsPathFor, resolveTarget } from '../../core/zip';
import type { Workbook } from '../model/workbook';
import type { Sheet } from '../model/sheet';
import { attrs, escapeText, kids, parseTree, rootOf, setRawAttr, at } from './xmlTree';
import { readRels, type Rel } from './sheetParts';
import { writeSheet } from './sheetWriter';
import { writeStyles } from './stylesWriter';
import { writeSharedStrings } from './sharedStrings';
import { syncComments } from './commentsWriter';

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RT = R + '/';
const CT = {
  workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  sheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  sst: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  rels: 'application/vnd.openxmlformats-package.relationships+xml',
};

const WB_ORDER = [
  'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups',
  'externalReferences', 'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr',
  'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst',
];

class ContentTypes {
  defaults = new Map<string, string>();
  overrides = new Map<string, string>();

  static read(src: string | null): ContentTypes {
    const ct = new ContentTypes();
    if (!src) {
      ct.defaults.set('rels', CT.rels);
      ct.defaults.set('xml', 'application/xml');
      return ct;
    }
    const root = rootOf(parseTree(src));
    for (const d of kids(root, 'Default')) ct.defaults.set((at(d, 'Extension') ?? '').toLowerCase(), at(d, 'ContentType') ?? '');
    for (const o of kids(root, 'Override')) ct.overrides.set(at(o, 'PartName') ?? '', at(o, 'ContentType') ?? '');
    return ct;
  }

  set(path: string, type: string): void {
    this.overrides.set('/' + path, type);
  }
  remove(path: string): void {
    this.overrides.delete('/' + path);
  }

  write(): string {
    let s = XML_HEADER + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">';
    for (const [e, t] of this.defaults) s += `<Default${attrs({ Extension: e, ContentType: t })}/>`;
    for (const [p, t] of this.overrides) s += `<Override${attrs({ PartName: p, ContentType: t })}/>`;
    return s + '</Types>';
  }
}

function relsXml(rels: Rel[]): string {
  let s = XML_HEADER + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
  for (const r of rels) s += `<Relationship${attrs({ Id: r.id, Type: r.type, Target: r.target, TargetMode: r.external ? 'External' : undefined })}/>`;
  return s + '</Relationships>';
}


function newId(used: Set<string>): string {
  let k = used.size + 1;
  while (used.has('rId' + k)) k++;
  used.add('rId' + k);
  return 'rId' + k;
}

function scaffold(pkg: OpcPackage): void {
  pkg.setText(
    '_rels/.rels',
    relsXml([
      { id: 'rId1', type: RT + 'officeDocument', target: 'xl/workbook.xml', external: false },
      { id: 'rId2', type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml', external: false },
      { id: 'rId3', type: RT + 'extended-properties', target: 'docProps/app.xml', external: false },
    ])
  );
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  pkg.setText(
    'docProps/core.xml',
    XML_HEADER +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`
  );
  pkg.setText(
    'docProps/app.xml',
    XML_HEADER + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>snx-office</Application></Properties>'
  );
}

const TAB_SELECTED = new TextEncoder().encode('tabSelected="1"');

/**
 * A verbatim sheet that is no longer the active one must not stay tab-selected (Excel would group the
 * sheets). Patch the bytes in place (same length) without decoding the whole part.
 */
function unselectTab(pkg: OpcPackage, path: string): void {
  const bytes = pkg.bytes(path);
  if (!bytes) return;
  const limit = Math.min(bytes.length - TAB_SELECTED.length, 16384);
  outer: for (let i = 0; i <= limit; i++) {
    for (let k = 0; k < TAB_SELECTED.length; k++) if (bytes[i + k] !== TAB_SELECTED[k]) continue outer;
    const copy = bytes.slice();
    copy[i + TAB_SELECTED.length - 2] = 48; // '1' -> '0'
    pkg.setBytes(path, copy);
    return;
  }
}

function hasFormulas(s: Sheet): boolean {
  return s.formulas.length > 0 || s.sharedGroups.length > 0;
}

/** Serialise the workbook. Afterwards the workbook points at the new package and its sheets are clean. */
export function writeXlsx(wb: Workbook): Uint8Array {
  const pkg = new OpcPackage(new Map(wb.pkg ? wb.pkg.files : []));
  const fresh = !wb.pkg;
  if (fresh) scaffold(pkg);
  const wbPath = wb.workbookPath;
  const ct = ContentTypes.read(pkg.text('[Content_Types].xml'));
  if (fresh) {
    ct.set('docProps/core.xml', CT.core);
    ct.set('docProps/app.xml', CT.app);
  }
  ct.set(wbPath, CT.workbook);

  const wbRelsPath = relsPathFor(wbPath);
  const oldRels = readRels(pkg.text(wbRelsPath));
  const used = new Set(oldRels.map((r) => r.id));
  const keepRels: Rel[] = [];
  const sheetRelIds = new Set(wb.sheets.map((s) => s.rId).filter(Boolean));
  const kind = (r: Rel): string => r.type.slice(r.type.lastIndexOf('/') + 1);

  // Drop worksheets that no longer exist.
  for (const r of oldRels) {
    const k = kind(r);
    if ((k === 'worksheet' || k === 'chartsheet' || k === 'dialogsheet' || k === 'macrosheet') && !sheetRelIds.has(r.id)) {
      const p = resolveTarget(wbPath, r.target);
      pkg.delete(p);
      pkg.delete(relsPathFor(p));
      ct.remove(p);
      continue;
    }
    if (k === 'worksheet' || k === 'chartsheet' || k === 'dialogsheet' || k === 'macrosheet') continue; // re-added in sheet order
    keepRels.push(r);
  }

  // Worksheets.
  const sheetRels: Rel[] = [];
  const usedPaths = new Set(pkg.paths());
  let anyRewritten = false;
  let anyFormulas = false;
  for (const sheet of wb.sheets) {
    if (!sheet.partPath) {
      let n = 1;
      while (usedPaths.has(`xl/worksheets/sheet${n}.xml`)) n++;
      sheet.partPath = `xl/worksheets/sheet${n}.xml`;
      usedPaths.add(sheet.partPath);
    }
    if (!sheet.rId) sheet.rId = newId(used);
    const relType = RT + (sheet.kind === 'worksheet' ? 'worksheet' : sheet.kind);
    const old = oldRels.find((r) => r.id === sheet.rId);
    sheetRels.push(old ?? { id: sheet.rId, type: relType, target: '/' + sheet.partPath, external: false });
    if (sheet.kind !== 'worksheet') continue;
    const isActive = wb.sheets[wb.activeSheet] === sheet;
    const verbatim = (!sheet.loaded || !sheet.dirty) && pkg.has(sheet.partPath);
    if (verbatim) {
      if (!isActive) unselectTab(pkg, sheet.partPath);
      continue;
    }
    sheet.ensureLoaded();
    const sRelsPath = relsPathFor(sheet.partPath);
    const sRels = readRels(pkg.text(sRelsPath));
    let relsChanged = false;
    if (sheet.commentsEdited) {
      const ids = new Set(sRels.map((r) => r.id));
      relsChanged = syncComments({
        pkg,
        setOverride: (p, t) => ct.set(p, t),
        removeOverride: (p) => ct.remove(p),
        setDefault: (e, t) => ct.defaults.set(e, t),
        newRelId: () => newId(ids),
      }, sheet, sRels, wb.sheets.indexOf(sheet));
      sheet.commentsEdited = false;
    }
    const res = writeSheet(sheet, new Set(sRels.map((r) => r.id)), isActive);
    pkg.setText(sheet.partPath, res.xml);
    ct.set(sheet.partPath, CT.sheet);
    if (res.newRels.length || relsChanged) {
      for (const nr of res.newRels) sRels.push({ id: nr.id, type: RT + 'hyperlink', target: nr.target, external: true });
      pkg.setText(sRelsPath, relsXml(sRels));
    }
    anyRewritten = true;
    if (hasFormulas(sheet)) anyFormulas = true;
  }

  // calcChain is stale once formulas may have moved.
  if (anyRewritten) {
    for (let i = keepRels.length - 1; i >= 0; i--) {
      const r = keepRels[i]!;
      if (kind(r) === 'calcChain') {
        const p = resolveTarget(wbPath, r.target);
        pkg.delete(p);
        ct.remove(p);
        keepRels.splice(i, 1);
      }
    }
  }

  // Shared strings.
  let sstRel = keepRels.find((r) => kind(r) === 'sharedStrings');
  if (anyRewritten || fresh) {
    if (!sstRel) {
      sstRel = { id: newId(used), type: RT + 'sharedStrings', target: '/xl/sharedStrings.xml', external: false };
      keepRels.push(sstRel);
    }
    const p = resolveTarget(wbPath, sstRel.target);
    pkg.setText(p, writeSharedStrings(wb.strings));
    ct.set(p, CT.sst);
  }

  // Styles.
  let stRel = keepRels.find((r) => kind(r) === 'styles');
  if (wb.styles.dirty || !stRel) {
    if (!stRel) {
      stRel = { id: newId(used), type: RT + 'styles', target: '/xl/styles.xml', external: false };
      keepRels.push(stRel);
    }
    const p = resolveTarget(wbPath, stRel.target);
    pkg.setText(p, writeStyles(wb.styles));
    ct.set(p, CT.styles);
    wb.styles.dirty = false;
  }

  pkg.setText(wbPath, workbookXml(wb, anyFormulas));
  pkg.setText(wbRelsPath, relsXml([...sheetRels, ...keepRels]));
  pkg.setText('[Content_Types].xml', ct.write());

  const bytes = pkg.write();
  wb.pkg = pkg;
  for (const s of wb.sheets) if (s.loaded) s.dirty = false;
  wb.structureDirty = false;
  return bytes;
}

function workbookXml(wb: Workbook, ensureFullCalc: boolean): string {
  const rank = new Map(WB_ORDER.map((n, i) => [n, i]));
  const items: { name: string; rank: number; xml: string }[] = [];
  let last = -1;
  for (const r of wb.raw) {
    const rk = rank.get(r.name);
    last = rk ?? last + 0.001;
    items.push({ name: r.name, rank: last, xml: r.xml });
  }
  const find = (name: string): { xml: string } | undefined => items.find((x) => x.name === name);
  const add = (name: string, xml: string): void => {
    items.push({ name, rank: rank.get(name)!, xml });
  };

  const wpr = find('workbookPr');
  if (wpr) {
    if (wb.date1904 || /date1904=/.test(wpr.xml)) wpr.xml = setRawAttr(wpr.xml, 'date1904', wb.date1904 ? '1' : '0');
  } else add('workbookPr', wb.date1904 ? '<workbookPr date1904="1"/>' : '<workbookPr/>');

  const bv = find('bookViews');
  if (bv) {
    const m = /<(?:\w+:)?workbookView[\s/>]/.exec(bv.xml);
    if (m) bv.xml = bv.xml.slice(0, m.index) + setRawAttr(bv.xml.slice(m.index), 'activeTab', String(wb.activeSheet));
  } else add('bookViews', `<bookViews><workbookView activeTab="${wb.activeSheet}"/></bookViews>`);

  let sheets = '<sheets>';
  for (const s of wb.sheets) {
    sheets += `<sheet${attrs({ name: s.name, sheetId: s.sheetId, state: s.state === 'visible' ? undefined : s.state, 'r:id': s.rId })}/>`;
  }
  add('sheets', sheets + '</sheets>');

  if (wb.definedNames.length) {
    let dn = '<definedNames>';
    for (const d of wb.definedNames) {
      dn += `<definedName${attrs({ name: d.name, ...(d.extraAttrs ?? {}), localSheetId: d.localSheetId, hidden: d.hidden ? '1' : undefined })}>${escapeText(d.ref)}</definedName>`;
    }
    add('definedNames', dn + '</definedNames>');
  }

  if (ensureFullCalc) {
    const calc = find('calcPr');
    if (calc) calc.xml = setRawAttr(calc.xml, 'fullCalcOnLoad', '1');
    else add('calcPr', '<calcPr calcId="191029" fullCalcOnLoad="1"/>');
  }

  items.sort((x, y) => x.rank - y.rank);
  const root = wb.rootTag || `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${R}">`;
  const rootName = /^<([^\s>]+)/.exec(root)![1]!;
  return XML_HEADER + root + items.map((x) => x.xml).join('') + `</${rootName}>`;
}
