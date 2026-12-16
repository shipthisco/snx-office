/**
 * Numbering: level lookup (num → abstractNum with overrides), number formatting, bullet glyph mapping, a list
 * label service with counters, and creation of new list definitions for the editor.
 */
import type { AbstractNum, Block, DocxDocument, Num, NumLevel, Numbering, Paragraph } from './types';
import type { StyleResolver } from './styles';

export function emptyNumbering(): Numbering {
  return { abstracts: new Map(), nums: new Map(), dirty: false };
}

/** The effective level definition for numId/ilvl, honouring lvlOverride/lvl. */
export function getLevel(numbering: Numbering, numId: number, ilvl: number): NumLevel | undefined {
  const num = numbering.nums.get(numId);
  if (!num) return undefined;
  const ov = num.overrides.find((o) => o.ilvl === ilvl);
  if (ov?.lvl) return ov.lvl;
  const abs = resolveAbstract(numbering, num.abstractNumId);
  return abs?.levels.find((l) => l.ilvl === ilvl);
}

/** Follow numStyleLink indirection (abstract → numbering style → num → abstract) at most a few hops. */
function resolveAbstract(numbering: Numbering, absId: number): AbstractNum | undefined {
  let abs = numbering.abstracts.get(absId);
  for (let hop = 0; abs && abs.levels.length === 0 && abs.numStyleLink && hop < 4; hop++) {
    const link = abs.numStyleLink;
    const target = [...numbering.abstracts.values()].find((a) => a.styleLink === link && a !== abs);
    if (!target) break;
    abs = target;
  }
  return abs;
}

// ---------------------------------------------------------------- formatting

const ROMAN: [number, string][] = [
  [1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
  [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
];

function roman(n: number): string {
  if (n <= 0 || n >= 4000) return String(n);
  let s = '';
  for (const [v, r] of ROMAN) while (n >= v) {
    s += r;
    n -= v;
  }
  return s;
}

/** Word letters repeat: a..z, aa..zz, aaa.. */
function letters(n: number): string {
  if (n <= 0) return String(n);
  const ch = String.fromCharCode(97 + ((n - 1) % 26));
  return ch.repeat(Math.floor((n - 1) / 26) + 1);
}

const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve',
  'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];

function cardinal(n: number): string {
  if (n < 20) return ONES[n] ?? String(n);
  if (n < 100) return TENS[Math.floor(n / 10)] + (n % 10 ? '-' + ONES[n % 10] : '');
  if (n < 1000) return ONES[Math.floor(n / 100)] + ' hundred' + (n % 100 ? ' ' + cardinal(n % 100) : '');
  return String(n);
}

function ordinalSuffix(n: number): string {
  const m100 = n % 100;
  if (m100 >= 11 && m100 <= 13) return n + 'th';
  return n + (['th', 'st', 'nd', 'rd'][n % 10] ?? 'th');
}

const CHICAGO = ['*', '†', '‡', '§'];

export function formatNumber(n: number, fmt: string): string {
  switch (fmt) {
    case 'decimal':
      return String(n);
    case 'decimalZero':
      return n < 10 ? '0' + n : String(n);
    case 'upperRoman':
      return roman(n).toUpperCase();
    case 'lowerRoman':
      return roman(n);
    case 'upperLetter':
      return letters(n).toUpperCase();
    case 'lowerLetter':
      return letters(n);
    case 'ordinal':
      return ordinalSuffix(n);
    case 'cardinalText': {
      const s = cardinal(n);
      return s.charAt(0).toUpperCase() + s.slice(1);
    }
    case 'ordinalText': {
      const s = cardinal(n).replace(/one$/, 'first').replace(/two$/, 'second').replace(/three$/, 'third')
        .replace(/five$/, 'fifth').replace(/eight$/, 'eighth').replace(/nine$/, 'ninth').replace(/twelve$/, 'twelfth')
        .replace(/y$/, 'ieth');
      const o = /(first|second|third|fifth|eighth|ninth|twelfth|ieth)$/.test(s) ? s : s + 'th';
      return o.charAt(0).toUpperCase() + o.slice(1);
    }
    case 'decimalEnclosedCircle':
      return n >= 1 && n <= 20 ? String.fromCharCode(0x2460 + n - 1) : String(n);
    case 'decimalEnclosedParen':
      return `(${n})`;
    case 'decimalEnclosedFullstop':
      return n + '.';
    case 'chicago':
      return (CHICAGO[(n - 1) % 4] ?? '*').repeat(Math.floor((n - 1) / 4) + 1);
    case 'none':
      return '';
    case 'bullet':
      return '';
    default:
      return String(n);
  }
}

/** Symbol / Wingdings private-use bullet code points → Unicode equivalents. */
const BULLET_MAP: Record<number, string> = {
  0xf0b7: '•', 0x00b7: '•', 0xf0a7: '▪', 0xf0a8: '♦', 0xf0d8: '➢', 0xf076: '❖', 0xf0fc: '✓', 0xf06e: '■',
  0xf071: '❑', 0xf0e0: '➔', 0xf0de: '➔', 0xf06f: '○', 0xf0b2: '◊', 0xf0be: '—', 0xf02d: '–', 0xf0a1: '○',
  0xf0f0: '⇨', 0xf0d2: '✗', 0xf0fb: '✗', 0xf0a5: '◉',
};

/** Map a bullet glyph from a symbol font to a Unicode character renderable in any font. */
export function mapBulletChar(text: string, font?: string): { text: string; symbolMapped: boolean } {
  if (!text) return { text: '', symbolMapped: false };
  const code = text.charCodeAt(0);
  const symbolFont = !!font && /symbol|wingdings|webdings/i.test(font);
  const mapped = BULLET_MAP[code];
  if (mapped && (code >= 0xf000 || symbolFont)) return { text: mapped, symbolMapped: true };
  if (code >= 0xf020 && code <= 0xf0ff) return { text: String.fromCharCode(code - 0xf000), symbolMapped: true };
  return { text, symbolMapped: false };
}

// ---------------------------------------------------------------- list labels

export interface ListLabel {
  /** Display text, e.g. '1.', 'a)', '•'. */
  text: string;
  numId: number;
  ilvl: number;
  level: NumLevel;
  isBullet: boolean;
  /** What follows the label. */
  suff: 'tab' | 'space' | 'nothing';
  /** True when a symbol-font bullet was mapped to Unicode (render with the paragraph font, not the level font). */
  symbolMapped: boolean;
  /** The numeric value of this paragraph's level counter. */
  value: number;
}

/** Visit every paragraph of a block list in document order (into tables and wrappers). */
export function forEachParagraph(blocks: Block[], fn: (p: Paragraph, tableStyle?: string) => void, tableStyle?: string): void {
  for (const b of blocks) {
    if (b.type === 'p') fn(b, tableStyle);
    else if (b.type === 'tbl') {
      for (const r of b.rows) for (const c of r.cells) forEachParagraph(c.blocks, fn, b.props.style ?? tableStyle);
    } else if (b.type === 'wrap') forEachParagraph(b.blocks, fn, tableStyle);
  }
}

/**
 * Computes list labels for all body paragraphs in one linear pass, cached until `doc.listVersion` changes
 * (bumped by ops that can affect numbering: paragraph props, splits/merges, block insert/remove — not typing).
 */
export class ListLabeler {
  private labels = new Map<string, ListLabel>();
  private version = -1;

  constructor(private doc: DocxDocument, private resolver: StyleResolver) {}

  invalidate(): void {
    this.version = -1;
  }

  labelFor(paraId: string): ListLabel | undefined {
    this.ensure();
    return this.labels.get(paraId);
  }

  all(): Map<string, ListLabel> {
    this.ensure();
    return this.labels;
  }

  private ensure(): void {
    const v = this.doc.listVersion;
    if (v === this.version) return;
    this.version = v;
    this.labels = computeLabels(this.doc, this.resolver, this.doc.body.blocks);
  }
}

/** One pass over the blocks: counters per abstractNum and level; startOverride applies on first use of a num. */
export function computeLabels(doc: DocxDocument, resolver: StyleResolver, blocks: Block[]): Map<string, ListLabel> {
  const out = new Map<string, ListLabel>();
  const counters = new Map<number, (number | undefined)[]>();
  const seenNum = new Set<number>();
  const numbering = doc.numbering;
  // Fast reject: numbering comes only from direct numPr or the paragraph style (never the table style), so most
  // paragraphs of a large document are skipped without resolving their properties.
  const styleNum = new Map<string, boolean>();
  const maybeNumbered = (p: Paragraph): boolean => {
    if (p.props.numPr?.numId != null) return true;
    const id = p.props.styleId ?? resolver.defaultParagraphStyle();
    if (!id) return false;
    let v = styleNum.get(id);
    if (v === undefined) styleNum.set(id, (v = resolver.paragraphStyle(id).pPr.numPr?.numId != null));
    return v;
  };
  forEachParagraph(blocks, (p, tableStyle) => {
    if (!maybeNumbered(p)) return;
    const rp = resolver.paragraph(p.props, tableStyle ? { tableStyle } : undefined);
    if (!rp.numId || !rp.level) return;
    const numId = rp.numId;
    const num = numbering.nums.get(numId) as Num;
    let c = counters.get(num.abstractNumId);
    if (!c) counters.set(num.abstractNumId, (c = new Array<number | undefined>(9).fill(undefined)));
    const levelOf = (k: number): NumLevel | undefined => getLevel(numbering, numId, k);
    if (!seenNum.has(numId)) {
      seenNum.add(numId);
      for (const o of num.overrides) if (o.startOverride != null && o.ilvl < 9) c[o.ilvl] = o.startOverride - 1;
    }
    const L = Math.min(8, Math.max(0, rp.ilvl));
    const lvl = rp.level;
    const cur = c[L];
    c[L] = cur === undefined ? lvl.start : cur + 1;
    // Reset deeper levels unless their lvlRestart says otherwise (0 = never restart; n = restart after level n).
    for (let k = L + 1; k < 9; k++) {
      const restartAfter = levelOf(k)?.lvlRestart;
      if (restartAfter === 0) continue;
      if (restartAfter != null && restartAfter - 1 < L) continue;
      c[k] = undefined;
    }
    let text: string;
    let symbolMapped = false;
    const isBullet = lvl.numFmt === 'bullet';
    if (isBullet) {
      const m = mapBulletChar(lvl.lvlText, lvl.rPr?.rFonts?.ascii ?? lvl.rPr?.rFonts?.hAnsi);
      text = m.text;
      symbolMapped = m.symbolMapped;
    } else {
      const counts = c;
      text = lvl.lvlText.replace(/%([1-9])/g, (_m, d: string) => {
        const k = Number(d) - 1;
        const kl = levelOf(k);
        const val = counts[k] ?? kl?.start ?? 1;
        const fmt = lvl.isLgl && k < L ? 'decimal' : (kl?.numFmt ?? 'decimal');
        return formatNumber(val, fmt === 'bullet' ? 'decimal' : fmt);
      });
    }
    out.set(p.id, { text, numId, ilvl: L, level: lvl, isBullet, suff: lvl.suff ?? 'tab', symbolMapped, value: c[L] ?? lvl.start });
  });
  return out;
}

// ---------------------------------------------------------------- creating lists

const BULLETS = ['•', '◦', '▪'];
const NUM_FORMATS = ['decimal', 'lowerLetter', 'lowerRoman'];

function nsid(): string {
  return Math.floor(Math.random() * 0xffffffff).toString(16).toUpperCase().padStart(8, '0');
}

/** Create a new 9-level abstract definition. Returns its id. */
export function createAbstractNum(numbering: Numbering, kind: 'bullet' | 'decimal'): number {
  const id = Math.max(-1, ...numbering.abstracts.keys()) + 1;
  const levels: NumLevel[] = [];
  for (let i = 0; i < 9; i++) {
    const bullet = kind === 'bullet';
    levels.push({
      ilvl: i,
      start: 1,
      numFmt: bullet ? 'bullet' : NUM_FORMATS[i % 3],
      lvlText: bullet ? BULLETS[i % 3] : `%${i + 1}.`,
      lvlJc: bullet || i % 3 !== 2 ? 'left' : 'right',
      suff: 'tab',
      pPr: { ind: { left: 720 * (i + 1), hanging: 360 } },
      rPr: bullet ? { rFonts: { ascii: 'Arial', hAnsi: 'Arial', hint: 'default' } } : undefined,
    });
  }
  const abs: AbstractNum = { id, levels, multiLevelType: 'hybridMultilevel', nsid: nsid(), dirty: true };
  numbering.abstracts.set(id, abs);
  numbering.dirty = true;
  return id;
}

/** Create a w:num instance pointing at an abstract definition (optionally restarting at `start`). */
export function createNum(numbering: Numbering, abstractNumId: number, start?: number): number {
  const numId = Math.max(0, ...numbering.nums.keys()) + 1;
  numbering.nums.set(numId, {
    numId,
    abstractNumId,
    overrides: start != null ? [{ ilvl: 0, startOverride: start }] : [],
    dirty: true,
  });
  numbering.dirty = true;
  return numId;
}

const listCache = new WeakMap<Numbering, Partial<Record<'bullet' | 'decimal', number>>>();

/** A numId for a plain bulleted or numbered list, created once per document and reused. */
export function ensureList(numbering: Numbering, kind: 'bullet' | 'decimal'): number {
  let c = listCache.get(numbering);
  if (!c) listCache.set(numbering, (c = {}));
  const existing = c[kind];
  if (existing != null && numbering.nums.has(existing)) return existing;
  const numId = createNum(numbering, createAbstractNum(numbering, kind));
  c[kind] = numId;
  return numId;
}

/** True when the numbering definition for numId is a bullet list at the given level. */
export function isBulletList(numbering: Numbering, numId: number, ilvl = 0): boolean {
  return getLevel(numbering, numId, ilvl)?.numFmt === 'bullet';
}
