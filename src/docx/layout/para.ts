/**
 * Paragraph layout with caching. A paragraph's lines depend only on its content (rev), its resolved properties,
 * the column width and its list label, so they are cached on those and shared by every layout pass. Editing one
 * paragraph re-breaks only that paragraph.
 */
import type { DocxDocument, ListLabeler, Paragraph, StyleContext, StyleResolver } from '../model';
import { paragraphLength } from '../model';
import type { Measurer } from './measure';
import { runFont, type Token } from './tokens';
import { breakLines, type LineOpts } from './lines';
import type { ParaLayout } from './types';
import { borderSpec } from './table';
import { bandsKey, floatSpec, type Band, type FloatRef } from './floats';
import { TokenCache } from './retokenize';

export interface LayoutServices {
  doc: DocxDocument;
  resolver: StyleResolver;
  labeler: ListLabeler;
  measurer: Measurer;
}

interface Cached {
  pl: ParaLayout;
  ctxKey: string;
}

const AUTO_SPACING = 280; // 14pt, Word's HTML auto spacing

export function ctxKeyOf(ctx?: StyleContext): string {
  return ctx ? (ctx.tableStyle ?? '') + ':' + (ctx.conds ?? []).join(',') : '';
}

export class ParagraphLayouter {
  private cache = new WeakMap<Paragraph, Cached[]>();
  private wrapped = new WeakMap<Paragraph, Cached[]>();
  private toks = new TokenCache();

  constructor(private s: LayoutServices) {}

  /** Drop every cached layout (after style, theme or font changes). */
  clear(): void {
    this.cache = new WeakMap();
    this.wrapped = new WeakMap();
    this.toks.clear();
  }

  /**
   * Lay out `p` in a column `width` px wide. `numbered` = false skips list labels (header/footer paragraphs:
   * the labeler numbers body paragraphs only).
   */
  layout(p: Paragraph, width: number, ctx?: StyleContext, numbered = true, bands?: Band[]): ParaLayout {
    const { resolver, labeler, measurer: m } = this.s;
    const rp = resolver.paragraph(p.props, ctx);
    const lab = numbered && rp.numId ? labeler.labelFor(p.id) : undefined;
    const label = lab?.text ?? '';
    const key = ctxKeyOf(ctx) + (bands?.length ? '#' + bandsKey(bands) : '');
    // Layouts around floats are page-specific: one per paragraph is kept apart from the shared cache.
    const list = bands?.length ? this.wrapped.get(p) : this.cache.get(p);
    if (list) {
      for (const c of list) {
        const pl = c.pl;
        if (pl.rev === p.rev && pl.width === width && pl.label === label && c.ctxKey === key && pl.rp === rp) return pl;
      }
    }
    const env = { resolver, measurer: m, styleId: rp.styleId, ctx, trackAs: this.s.doc.trackAs };
    const info = { rtl: false };
    // A copy: line breaking and list labels modify the array; the cached tokens stay intact.
    const tokens = this.toks.tokens(p, env, rp, ctxKeyOf(ctx), info).slice();
    const markRun = resolver.run(p.props.rPr, rp.styleId, ctx);
    const markFont = runFont(m, markRun).font;
    if (lab && label) {
      const lr = resolver.labelRun(rp, p.props.rPr, ctx);
      let { font } = runFont(m, lr, label);
      if (lab.symbolMapped) font = m.font('Arial', font.sizePx, font.bold, font.italic);
      const lt: Token = {
        kind: 'label', start: 0, end: 0, text: label, w: m.width(font, label), font, run: lr, shift: 0, letterSpacing: 0, glue: false,
        asc: font.ascent, desc: font.descent, gap: Math.max(0, font.lineHeight - font.ascent - font.descent), jc: lab.level.lvlJc,
      };
      const pre: Token[] = [lt];
      if (lab.suff === 'tab') pre.push({ ...lt, kind: 'tab', text: '', w: 0, jc: undefined });
      else if (lab.suff === 'space') pre.push({ ...lt, kind: 'space', text: ' ', w: m.width(font, ' '), jc: undefined });
      tokens.unshift(...pre);
    }
    // Right-to-left paragraphs break lines in mirrored coordinates (x measured from the right edge, so indents, the
    // first line and tab stops work from the leading edge); finishLine maps tokens back to physical positions.
    const rtl = rp.bidi;
    const opts: LineOpts = {
      colWidth: width,
      indLeft: (rtl ? rp.indRight : rp.indLeft) / 15,
      indRight: (rtl ? rp.indLeft : rp.indRight) / 15,
      firstLine: rp.firstLine / 15,
      jc: rtl ? (rp.jc === 'right' ? 'left' : rp.jc === 'left' ? 'right' : rp.jc) : rp.jc,
      bidi: rtl ? 1 : info.rtl ? 0 : undefined,
      tabs: rp.tabs.map((t) => ({ pos: t.pos / 15, val: t.val, leader: t.leader })).sort((a, b) => a.pos - b.pos),
      defaultTab: (this.s.doc.settings.defaultTabStop || 720) / 15,
      line: rp.line,
      lineRule: rp.lineRule,
      markFont,
      length: paragraphLength(p),
    };
    if (bands?.length && !rtl) opts.bands = bands;
    const lines = breakLines(tokens, opts, m);
    let height = 0;
    for (const l of lines) height += l.height;
    const pl: ParaLayout = {
      para: p,
      rev: p.rev,
      width,
      label,
      rp,
      lines,
      height,
      spaceBefore: (rp.beforeAutospacing ? AUTO_SPACING : rp.spacingBefore) / 15,
      spaceAfter: (rp.afterAutospacing ? AUTO_SPACING : rp.spacingAfter) / 15,
      shd: rp.shdFill,
      borders: rp.borders
        ? {
            top: borderSpec(this.s.doc, rp.borders.top),
            bottom: borderSpec(this.s.doc, rp.borders.bottom),
            left: borderSpec(this.s.doc, rp.borders.left),
            right: borderSpec(this.s.doc, rp.borders.right),
          }
        : null,
    };
    const floats: FloatRef[] = [];
    for (const t of tokens) {
      const spec = t.float && t.img ? floatSpec(t.img) : null;
      if (spec && t.img) floats.push({ img: t.img, spec, y: 0 });
    }
    if (floats.length) pl.floats = floats;
    if (bands?.length) {
      pl.wrapped = true;
      this.wrapped.set(p, [{ pl, ctxKey: key }]);
      return pl;
    }
    const next = (list ?? []).filter((c) => c.pl.rev === p.rev).slice(-3);
    next.push({ pl, ctxKey: key });
    this.cache.set(p, next);
    return pl;
  }
}
