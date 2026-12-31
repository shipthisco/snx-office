/** Find in the document body (including table cells) and overlay rectangles for the matches on a page. */
import type { DocxDocument, Inline, Paragraph } from '../model';
import { inlineLength, paragraphText, paragraphs } from '../model';
import { xForOffset, type LayoutEngine, type PageLayout } from '../layout';
import type { OverlayRect } from './view';

export interface FindMatch {
  para: string;
  from: number;
  to: number;
}

export interface FindOptions {
  caseSensitive?: boolean;
  wholeWord?: boolean;
}

function escapeRe(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Every match in body order. Offsets are paragraph offsets (paragraphText has one character per offset). */
export function findInDocument(doc: DocxDocument, query: string, opts: FindOptions = {}): FindMatch[] {
  if (!query) return [];
  let src = escapeRe(query);
  if (opts.wholeWord) src = `(?<![\\p{L}\\p{N}_])${src}(?![\\p{L}\\p{N}_])`;
  const re = new RegExp(src, 'gu' + (opts.caseSensitive ? '' : 'i'));
  const out: FindMatch[] = [];
  const visit = (p: Paragraph): void => {
    const text = paragraphText(p);
    if (text.length < query.length) return;
    re.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = re.exec(text))) {
      if (!m[0].length) {
        re.lastIndex++;
        continue;
      }
      out.push({ para: p.id, from: m.index, to: m.index + m[0].length });
    }
  };
  for (const p of paragraphs(doc.body.blocks)) visit(p);
  return out;
}

/** A paragraph as quotes are compared with it: its text folded, the offset each character came from, its fields. */
interface Reading {
  of: Inline[];
  text: string;
  starts: number[];
  ends: number[];
  fields: number[][];
}

const readings = new WeakMap<Paragraph, Reading>();

/** Every script lays its digits out from 0 to 9 in a row, so a digit's value is its place in its row. */
const digitOf = (d: string): string => {
  let n = 0;
  while (/\p{Nd}/u.test(String.fromCodePoint(d.codePointAt(0)! - n - 1))) n++;
  return String(n % 10);
};

/** The same mark however it is written: the kind of quote mark, dash or digit, and vowel points, are no difference. */
export const foldMarks = (s: string): string =>
  s.replace(/[\p{Mn}\p{Cf}\p{Lm}]/gu, '').replace(/\p{Pd}/gu, '-').replace(/[\p{Pi}\p{Pf}']/gu, '"').replace(/[^\P{Nd}0-9]/gu, digitOf);

const fold = (s: string): string => foldMarks(s.normalize('NFKD').toLowerCase()).replace(/\s/g, '');

/** Read once per content: every edit gives the paragraph a new array. */
function readingOf(p: Paragraph): Reading {
  const kept = readings.get(p);
  if (kept?.of === p.inlines) return kept;
  const out: Reading = { of: p.inlines, text: '', starts: [], ends: [], fields: [] };
  let off = 0;
  const read = (list: Inline[], inField: boolean): void => {
    for (const i of list) {
      if (i.type === 'hyperlink' || (i.type === 'wrap' && (i.drawn ? i.tag !== 'w:ins' : i.tag !== 'w:del' && i.tag !== 'w:moveFrom'))) {
        read(i.children, inField);
        continue;
      }
      if (i.type === 'field') {
        const a = out.text.length;
        read(i.result, true);
        if (!inField) out.fields.push([a, out.text.length]);
      }
      if (i.type === 'text' && !i.props.vanish && !i.props.webHidden) {
        let at = off;
        for (const ch of i.text) {
          const folded = fold(ch);
          out.text += folded;
          // A field result maps to the field's one position, so a match in it covers the whole field.
          const from = inField ? off : at;
          at += ch.length;
          for (let k = 0; k < folded.length; k++) {
            out.starts.push(from);
            out.ends.push(inField ? off + 1 : at);
          }
        }
      }
      if (!inField) off += inlineLength(i);
    }
  };
  read(p.inlines, false);
  readings.set(p, out);
  return out;
}

/**
 * Where `quote` reads in the body; `paragraph` (1-based) picks among repeats: first match at or after it, else the first.
 * Drawn changes are read past: the quote is looked for in what the file holds.
 */
export function findQuote(doc: DocxDocument, quote: string, paragraph = 1): FindMatch | null {
  const want = fold(quote);
  if (!want) return null;
  const all = [...paragraphs(doc.body.blocks)].filter((p) => !p.drawn);
  const at = Math.max(0, paragraph - 1);
  for (const p of [...all.slice(at), ...all.slice(0, at)]) {
    const { text, starts, ends, fields } = readingOf(p);
    let k = text.indexOf(want);
    // A quote that stops inside a field result is passed over: the write would take the rest of the field with it.
    while (k >= 0 && fields.some(([a, b]) => (a < k && k < b) || (a < k + want.length && k + want.length < b))) k = text.indexOf(want, k + 1);
    if (k >= 0) return { para: p.id, from: starts[k], to: ends[k + want.length - 1] };
  }
  return null;
}

/** Find state: matches grouped by paragraph for fast per-page overlay painting, plus a current match. */
export class FindState {
  matches: FindMatch[] = [];
  current = -1;
  private byPara = new Map<string, number[]>();

  set(matches: FindMatch[]): void {
    this.matches = matches;
    this.current = matches.length ? 0 : -1;
    this.byPara = new Map();
    matches.forEach((m, i) => {
      const l = this.byPara.get(m.para);
      if (l) l.push(i);
      else this.byPara.set(m.para, [i]);
    });
  }

  clear(): void {
    this.set([]);
  }

  /** Overlay rects for the matches visible on a page. */
  overlay(engine: LayoutEngine, page: PageLayout): OverlayRect[] {
    if (!this.matches.length) return [];
    const out: OverlayRect[] = [];
    const m = engine.measurer;
    for (const pl of page.lines) {
      const idx = this.byPara.get(pl.pl.para.id);
      if (!idx) continue;
      const l = pl.line;
      for (const i of idx) {
        const fm = this.matches[i];
        if (fm.to <= l.start || fm.from >= l.end) continue;
        const x1 = xForOffset(m, pl, Math.max(fm.from, l.start));
        const x2 = xForOffset(m, pl, Math.min(fm.to, l.end));
        if (x2 <= x1) continue;
        out.push({ x: x1, y: pl.y, w: x2 - x1, h: l.height, cls: 'snx-docx-hl' + (i === this.current ? ' current' : '') });
      }
    }
    return out;
  }
}
