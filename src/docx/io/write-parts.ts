/** Serialising styles.xml, numbering.xml, .rels and [Content_Types].xml. */
import type { AbstractNum, Num, NumLevel, Numbering, Relationship, Style, StyleSheet } from '../model/types';
import { NS, XML_HEADER, escapeXml } from '../../core/xml';
import { cellPropsXml, paraPropsXml, rowPropsXml, runPropsXml, tablePropsXml, tag } from './write-props';
import { kids, scanXml } from './xml-scan';

const W_ROOT_NS = `xmlns:w="${NS.w}" xmlns:r="${NS.r}"`;

/** Make sure a root start tag declares the w: and r: prefixes our generated XML uses. */
export function ensureNs(rootOpen: string): string {
  let s = rootOpen;
  const add = (prefix: string, uri: string): void => {
    if (!new RegExp(`\\sxmlns:${prefix}=`).test(s)) s = s.replace(/\s*(\/?)>$/, ` xmlns:${prefix}="${uri}"$1>`);
  };
  add('w', NS.w);
  add('r', NS.r);
  return s;
}

/** Qualified name of a root start tag, to close it with the prefix it was opened with. */
export function rootName(open: string): string {
  return /^<([^\s>/]+)/.exec(open)?.[1] ?? 'w:document';
}

// ---------------------------------------------------------------- styles

export function styleXml(s: Style): string {
  if (s.raw && !s.dirty) return s.raw;
  let body = '';
  if (s.name) body += tag('w:name', { 'w:val': s.name });
  if (s.basedOn) body += tag('w:basedOn', { 'w:val': s.basedOn });
  if (s.next) body += tag('w:next', { 'w:val': s.next });
  if (s.link) body += tag('w:link', { 'w:val': s.link });
  if (s.uiPriority !== undefined) body += tag('w:uiPriority', { 'w:val': s.uiPriority });
  if (s.semiHidden) body += '<w:semiHidden/>';
  if (s.qFormat) body += '<w:qFormat/>';
  if (s.pPr) body += paraPropsXml(s.pPr);
  if (s.rPr) body += runPropsXml(s.rPr);
  if (s.tblPr) body += tablePropsXml(s.tblPr);
  if (s.trPr) body += rowPropsXml(s.trPr);
  if (s.tcPr) body += cellPropsXml(s.tcPr);
  for (const c of s.conds ?? []) {
    let cb = '';
    if (c.pPr) cb += paraPropsXml(c.pPr);
    if (c.rPr) cb += runPropsXml(c.rPr);
    if (c.tblPr) cb += tablePropsXml(c.tblPr);
    if (c.trPr) cb += rowPropsXml(c.trPr);
    if (c.tcPr) cb += cellPropsXml(c.tcPr);
    body += tag('w:tblStylePr', { 'w:type': c.type }, cb);
  }
  return tag('w:style', { 'w:type': s.type, 'w:default': s.isDefault ? '1' : undefined, 'w:styleId': s.id }, body);
}

export function stylesXml(sheet: StyleSheet): string {
  const open = ensureNs(sheet.rootOpen ?? `<w:styles ${W_ROOT_NS}>`);
  let s = XML_HEADER + open;
  if (sheet.docDefaultsRaw && !sheet.docDefaultsDirty) s += sheet.docDefaultsRaw;
  else {
    const r = runPropsXml(sheet.docDefaults.rPr);
    const p = paraPropsXml(sheet.docDefaults.pPr);
    s += `<w:docDefaults><w:rPrDefault>${r}</w:rPrDefault><w:pPrDefault>${p}</w:pPrDefault></w:docDefaults>`;
  }
  if (sheet.latentRaw) s += sheet.latentRaw;
  for (const st of sheet.styles.values()) s += styleXml(st);
  return s + `</${rootName(open)}>`;
}

// ---------------------------------------------------------------- numbering

function levelXml(l: NumLevel): string {
  if (l.raw) return l.raw;
  let b = tag('w:start', { 'w:val': l.start }) + tag('w:numFmt', { 'w:val': l.numFmt });
  if (l.lvlRestart !== undefined) b += tag('w:lvlRestart', { 'w:val': l.lvlRestart });
  if (l.pStyle) b += tag('w:pStyle', { 'w:val': l.pStyle });
  if (l.isLgl) b += '<w:isLgl/>';
  if (l.suff && l.suff !== 'tab') b += tag('w:suff', { 'w:val': l.suff });
  b += tag('w:lvlText', { 'w:val': l.lvlText });
  if (l.lvlJc) b += tag('w:lvlJc', { 'w:val': l.lvlJc });
  b += paraPropsXml(l.pPr) + runPropsXml(l.rPr);
  return tag('w:lvl', { 'w:ilvl': l.ilvl }, b);
}

function abstractXml(a: AbstractNum): string {
  if (a.raw && !a.dirty) return a.raw;
  let b = '';
  if (a.nsid) b += tag('w:nsid', { 'w:val': a.nsid });
  if (a.multiLevelType) b += tag('w:multiLevelType', { 'w:val': a.multiLevelType });
  if (a.styleLink) b += tag('w:styleLink', { 'w:val': a.styleLink });
  if (a.numStyleLink) b += tag('w:numStyleLink', { 'w:val': a.numStyleLink });
  for (const l of a.levels) b += levelXml(l);
  return tag('w:abstractNum', { 'w:abstractNumId': a.id }, b);
}

function numXml(n: Num): string {
  if (n.raw && !n.dirty) return n.raw;
  let b = tag('w:abstractNumId', { 'w:val': n.abstractNumId });
  for (const o of n.overrides) {
    let ob = '';
    if (o.startOverride !== undefined) ob += tag('w:startOverride', { 'w:val': o.startOverride });
    if (o.lvl) ob += levelXml(o.lvl);
    b += tag('w:lvlOverride', { 'w:ilvl': o.ilvl }, ob);
  }
  return tag('w:num', { 'w:numId': n.numId }, b);
}

export function numberingXml(n: Numbering): string {
  const open = ensureNs(n.rootOpen ?? `<w:numbering ${W_ROOT_NS}>`);
  let s = XML_HEADER + open + (n.extrasRaw ?? '');
  for (const a of n.abstracts.values()) s += abstractXml(a);
  for (const num of n.nums.values()) s += numXml(num);
  return s + (n.tailRaw ?? '') + `</${rootName(open)}>`;
}

// ---------------------------------------------------------------- relationships

export function relsXml(rels: Relationship[]): string {
  let s = XML_HEADER + `<Relationships xmlns="${NS.rel}">`;
  for (const r of rels) {
    s += `<Relationship Id="${escapeXml(r.id)}" Type="${escapeXml(r.type)}" Target="${escapeXml(r.target)}"${r.external ? ' TargetMode="External"' : ''}/>`;
  }
  return s + '</Relationships>';
}

/** Target of `path` relative to the folder of `fromPart` (both package paths without leading slash). */
export function relativeTarget(fromPart: string, path: string): string {
  const from = fromPart.split('/').slice(0, -1);
  const to = path.split('/');
  let i = 0;
  while (i < from.length && i < to.length - 1 && from[i] === to[i]) i++;
  return [...new Array<string>(from.length - i).fill('..'), ...to.slice(i)].join('/');
}

// ---------------------------------------------------------------- content types

export class ContentTypes {
  defaults = new Map<string, string>();
  overrides = new Map<string, string>();
  changed = false;

  static parse(xml: string | null): ContentTypes {
    const ct = new ContentTypes();
    if (!xml) {
      ct.changed = true;
      ct.defaults.set('rels', 'application/vnd.openxmlformats-package.relationships+xml');
      ct.defaults.set('xml', 'application/xml');
      return ct;
    }
    for (const c of kids(scanXml(xml))) {
      if (c.name === 'Default') ct.defaults.set((c.attrs['Extension'] ?? '').toLowerCase(), c.attrs['ContentType'] ?? '');
      else if (c.name === 'Override') ct.overrides.set(c.attrs['PartName'] ?? '', c.attrs['ContentType'] ?? '');
    }
    return ct;
  }

  ensureDefault(ext: string, type: string): void {
    const e = ext.toLowerCase();
    if (!this.defaults.has(e)) {
      this.defaults.set(e, type);
      this.changed = true;
    }
  }

  ensureOverride(path: string, type: string): void {
    const key = '/' + path.replace(/^\/+/, '');
    if (this.overrides.get(key) !== type) {
      this.overrides.set(key, type);
      this.changed = true;
    }
  }

  xml(): string {
    let s = XML_HEADER + `<Types xmlns="${NS.ct}">`;
    for (const [e, t] of this.defaults) s += `<Default Extension="${escapeXml(e)}" ContentType="${escapeXml(t)}"/>`;
    for (const [p, t] of this.overrides) s += `<Override PartName="${escapeXml(p)}" ContentType="${escapeXml(t)}"/>`;
    return s + '</Types>';
  }
}

export const IMAGE_MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
};

export const CT = {
  main: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
  styles: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
  numbering: 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml',
  settings: 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml',
  header: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  footer: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
} as const;
