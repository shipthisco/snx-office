/**
 * Style resolution: computes effective paragraph and run properties in OOXML cascade order, with caching.
 *
 * Paragraph: docDefaults.pPr → table style (+ conditional parts) → numbering level pPr (if numbering comes from the
 * style) → paragraph style chain (root first) → numbering level pPr (if numbering is direct) → direct pPr.
 * Run: docDefaults.rPr → table style rPr → paragraph style chain rPr → character style chain rPr → direct rPr,
 * where toggle properties (b, i, caps, ...) set by styles XOR across the table/paragraph/character levels and
 * direct formatting sets them absolutely.
 *
 * Results are cached on the identity of the (immutable) props objects, so repeated layout of unchanged runs is a
 * WeakMap lookup. Call invalidate() after changing styles, numbering or theme.
 */
import type { DocxDocument, NumLevel, ParaBorders, ParaProps, RunProps, Shading, Style, TabStop, VertAlign } from './types';
import { mergeParaProps, mergeRunProps } from './props';
import { resolveColor, resolveFonts } from './theme';
import { getLevel } from './numbering';
import { HIGHLIGHT_COLORS } from './units';

export interface ResolvedPara {
  styleId: string;
  jc: string;
  /** Twips. firstLine is negative for a hanging indent. */
  indLeft: number;
  indRight: number;
  firstLine: number;
  spacingBefore: number;
  spacingAfter: number;
  beforeAutospacing: boolean;
  afterAutospacing: boolean;
  /** 240ths of a line (auto) or twips (exact/atLeast). */
  line: number;
  lineRule: 'auto' | 'exact' | 'atLeast';
  keepNext: boolean;
  keepLines: boolean;
  pageBreakBefore: boolean;
  widowControl: boolean;
  contextualSpacing: boolean;
  bidi: boolean;
  outlineLvl?: number;
  tabs: TabStop[];
  borders?: ParaBorders;
  /** Resolved paragraph shading fill RRGGBB. */
  shdFill: string | null;
  /** Effective numbering (numId 0 / missing → undefined). */
  numId?: number;
  ilvl: number;
  /** The numbering level definition when numbered. */
  level?: NumLevel;
  /** Fully merged cascade (raw props), for anything not surfaced above. */
  props: ParaProps;
}

export interface ResolvedRun {
  /** Font family for Latin text (ascii slot), with hAnsi / eastAsia / cs alternatives. */
  font: string;
  fontHAnsi: string;
  fontEastAsia: string;
  fontCs: string;
  /** Font size in half-points. */
  sz: number;
  bold: boolean;
  italic: boolean;
  /** Underline style (single, double, dotted, ...) or null. */
  underline: string | null;
  underlineColor: string | null;
  strike: boolean;
  dstrike: boolean;
  caps: boolean;
  smallCaps: boolean;
  vanish: boolean;
  /** RRGGBB or null for auto. */
  color: string | null;
  /** CSS hex colour or null. */
  highlight: string | null;
  shdFill: string | null;
  vertAlign: VertAlign;
  /** Character spacing, twips. */
  spacing: number;
  /** Baseline shift, half-points. */
  position: number;
  /** Horizontal scale percent. */
  scale: number;
  rtl: boolean;
  lang?: string;
  props: RunProps;
}

/** Context for paragraphs inside tables: the table style and the conditional parts that apply to the cell. */
export interface StyleContext {
  tableStyle?: string;
  /** Conditional formatting types in increasing priority (e.g. ['wholeTable','band1Horz','firstRow']). */
  conds?: string[];
}

const TOGGLES = ['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'vanish', 'emboss', 'imprint', 'outline', 'shadow'] as const;
type ToggleKey = (typeof TOGGLES)[number];

const NO_CTX = '';

export class StyleResolver {
  private paraStyleCache = new Map<string, { pPr: ParaProps; rPr: RunProps }>();
  private charStyleCache = new Map<string, RunProps>();
  private tableStyleCache = new Map<string, { pPr: ParaProps; rPr: RunProps }>();
  private paraCache = new WeakMap<ParaProps, Map<string, ResolvedPara>>();
  private runCache = new WeakMap<RunProps, Map<string, ResolvedRun>>();
  private readonly EMPTY_RUN: RunProps = {};

  constructor(private doc: DocxDocument) {}

  invalidate(): void {
    this.paraStyleCache.clear();
    this.charStyleCache.clear();
    this.tableStyleCache.clear();
    this.paraCache = new WeakMap();
    this.runCache = new WeakMap();
  }

  /** The default paragraph style id (w:default="1"), usually 'Normal'. */
  defaultParagraphStyle(): string {
    for (const s of this.doc.styles.styles.values()) if (s.type === 'paragraph' && s.isDefault) return s.id;
    return this.doc.styles.styles.has('Normal') ? 'Normal' : '';
  }

  defaultTableStyle(): string | undefined {
    for (const s of this.doc.styles.styles.values()) if (s.type === 'table' && s.isDefault) return s.id;
    return undefined;
  }

  style(id: string | undefined): Style | undefined {
    return id ? this.doc.styles.styles.get(id) : undefined;
  }

  /** Style ids from root to `id` following basedOn (cycle-safe). */
  chain(id: string | undefined): Style[] {
    const out: Style[] = [];
    const seen = new Set<string>();
    let s = this.style(id);
    while (s && !seen.has(s.id) && out.length < 32) {
      seen.add(s.id);
      out.unshift(s);
      s = this.style(s.basedOn);
    }
    return out;
  }

  /** Merged pPr / rPr of a paragraph style including its basedOn chain. */
  paragraphStyle(id: string): { pPr: ParaProps; rPr: RunProps } {
    let r = this.paraStyleCache.get(id);
    if (!r) {
      const chain = this.chain(id);
      r = { pPr: mergeParaProps(...chain.map((s) => s.pPr)), rPr: mergeRunProps(...chain.map((s) => s.rPr)) };
      this.paraStyleCache.set(id, r);
    }
    return r;
  }

  characterStyle(id: string): RunProps {
    let r = this.charStyleCache.get(id);
    if (!r) {
      r = mergeRunProps(...this.chain(id).map((s) => s.rPr));
      this.charStyleCache.set(id, r);
    }
    return r;
  }

  /** Table style (chain + the given conditional parts in order). */
  tableStyle(ctx: StyleContext): { pPr: ParaProps; rPr: RunProps } {
    const id = ctx.tableStyle ?? this.defaultTableStyle();
    if (!id) return { pPr: {}, rPr: {} };
    const key = id + '|' + (ctx.conds ?? []).join(',');
    let r = this.tableStyleCache.get(key);
    if (!r) {
      const chain = this.chain(id);
      const pLayers: (ParaProps | undefined)[] = chain.map((s) => s.pPr);
      const rLayers: (RunProps | undefined)[] = chain.map((s) => s.rPr);
      for (const c of ctx.conds ?? []) {
        for (const s of chain) {
          const cond = s.conds?.find((x) => x.type === c);
          if (cond) {
            pLayers.push(cond.pPr);
            rLayers.push(cond.rPr);
          }
        }
      }
      r = { pPr: mergeParaProps(...pLayers), rPr: mergeRunProps(...rLayers) };
      this.tableStyleCache.set(key, r);
    }
    return r;
  }

  /** Effective paragraph properties. */
  paragraph(direct: ParaProps, ctx?: StyleContext): ResolvedPara {
    const key = ctxKey(ctx);
    let m = this.paraCache.get(direct);
    const hit = m?.get(key);
    if (hit) return hit;
    const res = this.computeParagraph(direct, ctx);
    if (!m) this.paraCache.set(direct, (m = new Map()));
    m.set(key, res);
    return res;
  }

  private computeParagraph(direct: ParaProps, ctx?: StyleContext): ResolvedPara {
    const styleId = direct.styleId ?? this.defaultParagraphStyle();
    const st = styleId ? this.paragraphStyle(styleId) : { pPr: {}, rPr: {} };
    const tbl = ctx ? this.tableStyle(ctx).pPr : undefined;
    // Effective numbering: direct numPr wins (per key), then style.
    const numId = direct.numPr?.numId ?? st.pPr.numPr?.numId;
    const ilvl = direct.numPr?.ilvl ?? st.pPr.numPr?.ilvl ?? 0;
    const level = numId ? getLevel(this.doc.numbering, numId, ilvl) : undefined;
    const numDirect = direct.numPr?.numId != null;
    const merged = numDirect
      ? mergeParaProps(this.doc.styles.docDefaults.pPr, tbl, st.pPr, level?.pPr, stripStyle(direct))
      : mergeParaProps(this.doc.styles.docDefaults.pPr, tbl, level?.pPr, st.pPr, stripStyle(direct));
    const ind = merged.ind ?? {};
    const sp = merged.spacing ?? {};
    const theme = this.doc.theme;
    return {
      styleId,
      jc: normJc(merged.jc, !!merged.bidi),
      // Word treats left/right (and start/end) as leading/trailing in right-to-left paragraphs; these are physical.
      indLeft: (merged.bidi ? (ind.right ?? ind.end) : (ind.left ?? ind.start)) ?? 0,
      indRight: (merged.bidi ? (ind.left ?? ind.start) : (ind.right ?? ind.end)) ?? 0,
      firstLine: ind.hanging != null ? -ind.hanging : (ind.firstLine ?? 0),
      spacingBefore: sp.before ?? 0,
      spacingAfter: sp.after ?? 0,
      beforeAutospacing: !!sp.beforeAutospacing,
      afterAutospacing: !!sp.afterAutospacing,
      line: sp.line ?? 240,
      lineRule: sp.lineRule ?? 'auto',
      keepNext: !!merged.keepNext,
      keepLines: !!merged.keepLines,
      pageBreakBefore: !!merged.pageBreakBefore,
      widowControl: merged.widowControl ?? true,
      contextualSpacing: !!merged.contextualSpacing,
      bidi: !!merged.bidi,
      outlineLvl: merged.outlineLvl,
      tabs: (merged.tabs ?? []).filter((t) => t.val !== 'clear'),
      borders: merged.borders,
      shdFill: shadingFill(theme, merged.shd),
      numId: numId && numId > 0 && level ? numId : undefined,
      ilvl,
      level: numId && numId > 0 ? level : undefined,
      props: merged,
    };
  }

  /**
   * Effective run properties for a run in a paragraph whose (effective) style is `paraStyleId`.
   * Pass the paragraph's ResolvedPara.styleId.
   */
  run(direct: RunProps | undefined, paraStyleId: string, ctx?: StyleContext): ResolvedRun {
    const d = direct ?? this.EMPTY_RUN;
    const key = paraStyleId + '|' + ctxKey(ctx);
    let m = this.runCache.get(d);
    const hit = m?.get(key);
    if (hit) return hit;
    const res = this.computeRun(d, paraStyleId, ctx);
    if (!m) this.runCache.set(d, (m = new Map()));
    m.set(key, res);
    return res;
  }

  /** Run props for a numbering label: paragraph mark props + level rPr. */
  labelRun(para: ResolvedPara, markProps: RunProps | undefined, ctx?: StyleContext): ResolvedRun {
    const lvl = para.level?.rPr;
    const merged = lvl ? mergeRunProps(stripRunStyle(markProps), lvl) : markProps;
    return this.run(merged, para.styleId, ctx);
  }

  private computeRun(direct: RunProps, paraStyleId: string, ctx?: StyleContext): ResolvedRun {
    const defaults = this.doc.styles.docDefaults.rPr ?? {};
    const levels: RunProps[] = [];
    if (ctx) levels.push(this.tableStyle(ctx).rPr);
    if (paraStyleId) levels.push(this.paragraphStyle(paraStyleId).rPr);
    if (direct.rStyle) levels.push(this.characterStyle(direct.rStyle));
    const merged = mergeRunProps(defaults, ...levels, direct);
    // Toggle properties: XOR of the style levels on top of defaults; direct formatting is absolute.
    for (const k of TOGGLES) {
      if (direct[k] !== undefined) continue;
      let v = !!defaults[k];
      for (const l of levels) if (l[k] === true) v = !v;
      (merged as Record<ToggleKey, boolean | undefined>)[k] = v;
    }
    const theme = this.doc.theme;
    const f = resolveFonts(theme, merged.rFonts);
    const font = f.ascii ?? f.hAnsi ?? 'Calibri';
    return {
      font,
      fontHAnsi: f.hAnsi ?? font,
      fontEastAsia: f.eastAsia ?? font,
      fontCs: f.cs ?? font,
      sz: merged.sz ?? 20,
      bold: !!merged.b,
      italic: !!merged.i,
      underline: merged.u && merged.u.val !== 'none' ? merged.u.val : null,
      underlineColor: merged.u ? resolveColor(theme, { val: merged.u.color, themeColor: merged.u.themeColor }) : null,
      strike: !!merged.strike,
      dstrike: !!merged.dstrike,
      caps: !!merged.caps,
      smallCaps: !!merged.smallCaps,
      vanish: !!merged.vanish,
      color: resolveColor(theme, merged.color),
      highlight: merged.highlight && merged.highlight !== 'none' ? (HIGHLIGHT_COLORS[merged.highlight] ?? null) : null,
      shdFill: shadingFill(theme, merged.shd),
      vertAlign: merged.vertAlign ?? 'baseline',
      spacing: merged.spacing ?? 0,
      position: merged.position ?? 0,
      scale: merged.w ?? 100,
      rtl: !!merged.rtl,
      lang: merged.lang?.val,
      props: merged,
    };
  }
}

function ctxKey(ctx?: StyleContext): string {
  if (!ctx) return NO_CTX;
  return (ctx.tableStyle ?? '*') + ':' + (ctx.conds ?? []).join(',');
}

function stripStyle(p: ParaProps): ParaProps {
  if (p.styleId === undefined) return p;
  const { styleId: _s, ...rest } = p;
  return rest;
}

function stripRunStyle(r: RunProps | undefined): RunProps | undefined {
  if (!r || r.rStyle === undefined) return r;
  const { rStyle: _s, ...rest } = r;
  return rest;
}

/** Physical alignment. In a right-to-left paragraph Word reads left/start as the leading (right) edge. */
function normJc(jc: string | undefined, bidi: boolean): string {
  switch (jc) {
    case 'center':
    case 'both':
    case 'distribute':
      return jc;
    case 'right':
    case 'end':
      return bidi ? 'left' : 'right';
    case 'left':
    case 'start':
    default:
      return bidi ? 'right' : 'left';
  }
}

/** Resolved shading fill (RRGGBB) or null for none/auto. */
export function shadingFill(theme: DocxDocument['theme'], shd: Shading | undefined): string | null {
  if (!shd) return null;
  const fill = resolveColor(theme, { val: shd.fill, themeColor: shd.themeFill, themeTint: shd.themeFillTint, themeShade: shd.themeFillShade });
  if (fill) return fill;
  if (shd.val === 'solid') return resolveColor(theme, { val: shd.color, themeColor: shd.themeColor }) ?? '000000';
  return null;
}
