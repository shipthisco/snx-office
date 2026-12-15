/** Reading auxiliary parts: relationships, styles, numbering, theme, settings. */
import type { AbstractNum, Num, NumLevel, Numbering, Relationship, Settings, Style, StyleSheet, StyleType, TableStyleCond, Theme } from '../model/types';
import { defaultTheme } from '../model/theme';
import { emptyNumbering } from '../model/numbering';
import { parseIntOr, parseOnOff } from '../model/units';
import { kid, kids, rawOf, scanXml, type XEl } from './xml-scan';
import { readCellProps, readParaProps, readRowProps, readRunProps, readTableProps } from './read-props';

export function readRels(xml: string | null): Relationship[] {
  if (!xml) return [];
  const root = scanXml(xml);
  return kids(root)
    .filter((r) => r.name === 'Relationship')
    .map((r) => {
      const rel: Relationship = { id: r.attrs['Id'] ?? '', type: r.attrs['Type'] ?? '', target: r.attrs['Target'] ?? '' };
      if (r.attrs['TargetMode'] === 'External') rel.external = true;
      return rel;
    });
}

/** Start tag of the root element, verbatim (keeps namespace declarations and mc:Ignorable). */
export function rootOpenTag(src: string, root: XEl): string {
  return src.slice(root.s, root.o);
}

// ---------------------------------------------------------------- styles

export function emptyStyleSheet(): StyleSheet {
  return { docDefaults: {}, styles: new Map(), dirty: false };
}

export function readStyles(xml: string | null): StyleSheet {
  const sheet = emptyStyleSheet();
  if (!xml) return sheet;
  const root = scanXml(xml);
  sheet.rootOpen = rootOpenTag(xml, root);
  for (const c of kids(root)) {
    if (c.name === 'w:docDefaults') {
      sheet.docDefaultsRaw = rawOf(xml, c);
      const rPr = kid(kid(c, 'w:rPrDefault'), 'w:rPr');
      const pPr = kid(kid(c, 'w:pPrDefault'), 'w:pPr');
      if (rPr) sheet.docDefaults.rPr = readRunProps(xml, rPr);
      if (pPr) sheet.docDefaults.pPr = readParaProps(xml, pPr).props;
    } else if (c.name === 'w:latentStyles') {
      sheet.latentRaw = rawOf(xml, c);
    } else if (c.name === 'w:style') {
      const s = readStyle(xml, c);
      sheet.styles.set(s.id, s);
    }
  }
  return sheet;
}

function readStyle(src: string, el: XEl): Style {
  const s: Style = {
    id: el.attrs['w:styleId'] ?? '',
    type: (el.attrs['w:type'] as StyleType) ?? 'paragraph',
    raw: rawOf(src, el),
  };
  if (el.attrs['w:default'] != null && parseOnOff(el.attrs['w:default'])) s.isDefault = true;
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:name':
        s.name = c.attrs['w:val'];
        break;
      case 'w:basedOn':
        s.basedOn = c.attrs['w:val'];
        break;
      case 'w:next':
        s.next = c.attrs['w:val'];
        break;
      case 'w:link':
        s.link = c.attrs['w:val'];
        break;
      case 'w:uiPriority':
        s.uiPriority = parseIntOr(c.attrs['w:val']);
        break;
      case 'w:qFormat':
        s.qFormat = parseOnOff(c.attrs['w:val']);
        break;
      case 'w:semiHidden':
        s.semiHidden = parseOnOff(c.attrs['w:val']);
        break;
      case 'w:pPr':
        s.pPr = readParaProps(src, c).props;
        break;
      case 'w:rPr':
        s.rPr = readRunProps(src, c);
        break;
      case 'w:tblPr':
        s.tblPr = readTableProps(src, c);
        break;
      case 'w:trPr':
        s.trPr = readRowProps(src, c);
        break;
      case 'w:tcPr':
        s.tcPr = readCellProps(src, c);
        break;
      case 'w:tblStylePr': {
        const cond: TableStyleCond = { type: c.attrs['w:type'] ?? 'wholeTable' };
        for (const k of kids(c)) {
          if (k.name === 'w:pPr') cond.pPr = readParaProps(src, k).props;
          else if (k.name === 'w:rPr') cond.rPr = readRunProps(src, k);
          else if (k.name === 'w:tblPr') cond.tblPr = readTableProps(src, k);
          else if (k.name === 'w:trPr') cond.trPr = readRowProps(src, k);
          else if (k.name === 'w:tcPr') cond.tcPr = readCellProps(src, k);
        }
        (s.conds ??= []).push(cond);
        break;
      }
    }
  }
  return s;
}

// ---------------------------------------------------------------- numbering

export function readNumbering(xml: string | null): Numbering {
  const n = emptyNumbering();
  if (!xml) return n;
  const root = scanXml(xml);
  n.rootOpen = rootOpenTag(xml, root);
  let before = '';
  let after = '';
  for (const c of kids(root)) {
    if (c.name === 'w:abstractNum') {
      const a = readAbstract(xml, c);
      n.abstracts.set(a.id, a);
    } else if (c.name === 'w:num') {
      const num = readNum(xml, c);
      n.nums.set(num.numId, num);
    } else if (n.nums.size || n.abstracts.size) after += rawOf(xml, c);
    else before += rawOf(xml, c);
  }
  if (before) n.extrasRaw = before;
  if (after) n.tailRaw = after;
  return n;
}

function readAbstract(src: string, el: XEl): AbstractNum {
  const a: AbstractNum = { id: parseIntOr(el.attrs['w:abstractNumId'], 0) ?? 0, levels: [], raw: rawOf(src, el) };
  for (const c of kids(el)) {
    switch (c.name) {
      case 'w:nsid':
        a.nsid = c.attrs['w:val'];
        break;
      case 'w:multiLevelType':
        a.multiLevelType = c.attrs['w:val'];
        break;
      case 'w:styleLink':
        a.styleLink = c.attrs['w:val'];
        break;
      case 'w:numStyleLink':
        a.numStyleLink = c.attrs['w:val'];
        break;
      case 'w:lvl':
        a.levels.push(readLevel(src, c));
        break;
    }
  }
  return a;
}

export function readLevel(src: string, el: XEl): NumLevel {
  const l: NumLevel = { ilvl: parseIntOr(el.attrs['w:ilvl'], 0) ?? 0, start: 1, numFmt: 'decimal', lvlText: '', raw: rawOf(src, el) };
  for (const c of kids(el)) {
    const val = c.attrs['w:val'];
    switch (c.name) {
      case 'w:start':
        l.start = parseIntOr(val, 1) ?? 1;
        break;
      case 'w:numFmt':
        l.numFmt = val ?? 'decimal';
        break;
      case 'w:lvlText':
        l.lvlText = val ?? '';
        break;
      case 'w:lvlJc':
        l.lvlJc = val;
        break;
      case 'w:suff':
        l.suff = (val as NumLevel['suff']) ?? 'tab';
        break;
      case 'w:lvlRestart':
        l.lvlRestart = parseIntOr(val);
        break;
      case 'w:isLgl':
        l.isLgl = parseOnOff(val);
        break;
      case 'w:pStyle':
        l.pStyle = val;
        break;
      case 'w:pPr':
        l.pPr = readParaProps(src, c).props;
        break;
      case 'w:rPr':
        l.rPr = readRunProps(src, c);
        break;
    }
  }
  return l;
}

function readNum(src: string, el: XEl): Num {
  const num: Num = { numId: parseIntOr(el.attrs['w:numId'], 0) ?? 0, abstractNumId: 0, overrides: [], raw: rawOf(src, el) };
  for (const c of kids(el)) {
    if (c.name === 'w:abstractNumId') num.abstractNumId = parseIntOr(c.attrs['w:val'], 0) ?? 0;
    else if (c.name === 'w:lvlOverride') {
      const ilvl = parseIntOr(c.attrs['w:ilvl'], 0) ?? 0;
      const o: Num['overrides'][number] = { ilvl };
      const so = kid(c, 'w:startOverride');
      if (so) o.startOverride = parseIntOr(so.attrs['w:val'], 1);
      const lvl = kid(c, 'w:lvl');
      if (lvl) o.lvl = readLevel(src, lvl);
      num.overrides.push(o);
    }
  }
  return num;
}

// ---------------------------------------------------------------- theme, settings

export function readTheme(xml: string | null): Theme {
  const t = defaultTheme();
  if (!xml) return t;
  const root = scanXml(xml);
  const el = kid(root, 'a:themeElements');
  const clr = kid(el, 'a:clrScheme');
  if (clr) {
    for (const c of kids(clr)) {
      const slot = c.name.replace(/^a:/, '');
      const srgb = kid(c, 'a:srgbClr');
      const sys = kid(c, 'a:sysClr');
      const val = srgb?.attrs['val'] ?? sys?.attrs['lastClr'];
      if (val) t.colors[slot] = val.toUpperCase();
    }
  }
  const fonts = kid(el, 'a:fontScheme');
  const read = (k: XEl | undefined, into: Theme['majorFont']): void => {
    if (!k) return;
    into.latin = kid(k, 'a:latin')?.attrs['typeface'] ?? into.latin;
    into.ea = kid(k, 'a:ea')?.attrs['typeface'] ?? into.ea;
    into.cs = kid(k, 'a:cs')?.attrs['typeface'] ?? into.cs;
  };
  read(kid(fonts, 'a:majorFont'), t.majorFont);
  read(kid(fonts, 'a:minorFont'), t.minorFont);
  return t;
}

export function readSettings(xml: string | null): Settings {
  const s: Settings = { defaultTabStop: 720, evenAndOddHeaders: false };
  if (!xml) return s;
  const root = scanXml(xml);
  for (const c of kids(root)) {
    if (c.name === 'w:defaultTabStop') s.defaultTabStop = parseIntOr(c.attrs['w:val'], 720) ?? 720;
    else if (c.name === 'w:evenAndOddHeaders') s.evenAndOddHeaders = parseOnOff(c.attrs['w:val']);
    else if (c.name === 'w:compat') {
      for (const k of kids(c)) if (k.name === 'w:compatSetting' && k.attrs['w:name'] === 'compatibilityMode') s.compatMode = parseIntOr(k.attrs['w:val']);
    }
  }
  return s;
}
