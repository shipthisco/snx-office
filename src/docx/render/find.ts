/** Find in the document body (including table cells) and overlay rectangles for the matches on a page. */
import type { DocxDocument, Paragraph } from '../model';
import { paragraphText, paragraphs } from '../model';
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
