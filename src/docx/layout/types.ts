/**
 * Layout output: plain data, no DOM. All lengths are CSS px (96/in) unless noted.
 *
 * A page holds a flat list of placed lines (body lines in document order, including lines inside table cells),
 * decorations (shading rectangles, borders) and the header/footer flows. Line objects come from the paragraph
 * layout cache and are shared between layouts while the paragraph is unchanged, so the renderer can reuse the
 * DOM of identical lines and incremental layout allocates little.
 */
import type { Block, FieldInline, ImageInline, Paragraph, ResolvedPara, ResolvedRun } from '../model';
import type { FloatRef, PlacedFloat } from './floats';

/** A concrete font as used for measuring and drawing. */
export interface FontSpec {
  /** Cache key. */
  key: string;
  /** CSS/canvas font shorthand, e.g. 'italic bold 14.667px "Calibri", Carlito, Arial, sans-serif'. */
  css: string;
  /** CSS font-family list. */
  family: string;
  sizePx: number;
  bold: boolean;
  italic: boolean;
  /** Horizontal scale applied when a metric-incompatible substitute is drawn (Calibri drawn with Arial: ~0.9). */
  scale: number;
  /** Word-style line metrics (px): ascent, descent and natural single line height. */
  ascent: number;
  descent: number;
  lineHeight: number;
  /** Metrics of the font the browser actually draws with (px), to place the CSS baseline exactly. */
  drawAscent: number;
  drawDescent: number;
}

export type FragKind = 'text' | 'tab' | 'image' | 'field' | 'label' | 'break';

export interface Frag {
  kind: FragKind;
  /** Left edge relative to the paragraph's column (the text area left edge), px. */
  x: number;
  w: number;
  /** Paragraph offsets covered [start, end). A label has start === end. */
  start: number;
  end: number;
  /** Displayed text (case transforms applied). For tabs/breaks: ''. */
  text: string;
  font: FontSpec;
  run: ResolvedRun;
  /** Baseline shift (positive = up), px. */
  shift: number;
  /** Extra px per space (justified lines). */
  wordSpacing: number;
  /** Extra px per character (w:spacing). */
  letterSpacing: number;
  img?: ImageInline;
  field?: FieldInline;
  /** 'PAGE' | 'NUMPAGES' when the text must be substituted at render time. */
  pageField?: 'PAGE' | 'NUMPAGES' | 'SECTIONPAGES';
  href?: string;
  /** Tracked change. */
  rev?: 'ins' | 'del';
  /** The change is by someone other than the author whose edits are tracked. */
  theirs?: boolean;
  /** Footnote/endnote reference ('f:<id>' / 'e:<id>'). */
  note?: string;
  /** Tab leader character. */
  leader?: string;
  /** Height for images, px. */
  h?: number;
  /** Right-to-left fragment (odd bidi level): its first character is drawn at the right edge. */
  rtl?: boolean;
  /** Anchored picture: not drawn in the line (see PageLayout.floats). */
  float?: boolean;
}

export interface Line {
  /** Paragraph offsets [start, end). The last line's end equals the paragraph length. */
  start: number;
  end: number;
  /** Line box height (line spacing applied) and baseline offset from the line top, px. */
  height: number;
  baseline: number;
  /** Left/right of the available text area of this line, relative to the column, px (indents applied). */
  left: number;
  right: number;
  /** Width of the content excluding trailing spaces, px. */
  width: number;
  frags: Frag[];
  /** Line ends with an explicit break. */
  brk?: 'line' | 'page' | 'column';
  /** Last line of the paragraph. */
  last: boolean;
  /** Bidi line: fragments stay in logical order but their x is visual (not ascending). 1 = right-to-left paragraph. */
  bidi?: 0 | 1;
}

export interface ParaLayout {
  para: Paragraph;
  rev: number;
  /** Column width this was laid out at, px. */
  width: number;
  /** Numbering label text ('' when none). */
  label: string;
  rp: ResolvedPara;
  lines: Line[];
  /** Sum of line heights, px. */
  height: number;
  spaceBefore: number;
  spaceAfter: number;
  /** Paragraph shading fill (RRGGBB) or null. */
  shd: string | null;
  /** Resolved paragraph borders, or null when none. */
  borders: { top: BorderSpec | null; bottom: BorderSpec | null; left: BorderSpec | null; right: BorderSpec | null } | null;
  /** Anchored pictures of the paragraph (y = 0: the paragraph top). */
  floats?: FloatRef[];
  /** Laid out around floats on a particular page (not the shared cached layout). */
  wrapped?: boolean;
}

export interface BorderSpec {
  width: number;
  color: string;
  style: string;
}

/** A line placed on a page (or in a flow): page px coordinates of the column left edge and line top. */
export interface PlacedLine {
  line: Line;
  pl: ParaLayout;
  x: number;
  y: number;
  /** Horizontal extent of the containing column (cell content box or page text area), for hit testing. */
  boxL: number;
  boxR: number;
}

export type Decor =
  | { t: 'rect'; x: number; y: number; w: number; h: number; fill: string }
  | { t: 'line'; x1: number; y1: number; x2: number; y2: number; width: number; color: string; style: string };

/** A laid-out block list without pagination (table cell, header, footer). Coordinates relative to its origin. */
export interface Flow {
  lines: PlacedLine[];
  decor: Decor[];
  height: number;
  /** Anchored pictures, y = top of the anchoring paragraph in flow coordinates. */
  floats?: FloatRef[];
}

/** State needed to start laying out a page; also identifies where a page begins. */
export interface PageStart {
  /** Index into the flattened body block list. */
  flat: number;
  /** The block at `flat` (identity check for convergence). Null at the end. */
  block: Block | null;
  /** Its rev when this state was produced. */
  blockRev: number;
  /** Paragraph line index, or table row index. */
  line: number;
  /** The table row at `line` when the block is a table (row identity for converging inside a table). */
  row?: object | null;
  /** Split table row: per-cell content offsets already shown, px. */
  sub: number[] | null;
  section: number;
  pageInSection: number;
  /** 0-based page index and displayed page number. */
  index: number;
  number: number;
  /** Space after of the previous paragraph and its style (contextual spacing), carried across nothing: reset per page. */
  hardBreak: boolean;
  /** Insert a blank page first (evenPage/oddPage section starts). */
  blank: boolean;
  /** Paragraph continued from the previous page that was laid out around floats there (its line breaks). */
  pl?: ParaLayout;
}

export interface PageLayout {
  index: number;
  /** Displayed page number. */
  number: number;
  section: number;
  pageInSection: number;
  width: number;
  height: number;
  /** Text area. */
  left: number;
  right: number;
  top: number;
  bottom: number;
  lines: PlacedLine[];
  decor: Decor[];
  header?: { flow: Flow; y: number; part: string };
  footer?: { flow: Flow; y: number; part: string };
  /** Footnotes shown at the bottom of the text area (y = separator top; flow starts below the separator). */
  notes?: { flow: Flow; y: number };
  start: PageStart;
  /** True when a line on this page or its header/footer shows PAGE/NUMPAGES fields. */
  hasPageFields: boolean;
  /** Flat index of the last block that has content on this page. */
  lastFlat: number;
  /** Anchored pictures on this page (page px), body and header/footer. */
  floats?: PlacedFloat[];
}

/** A rectangle on a page, px. */
export interface PageRect {
  page: number;
  x: number;
  y: number;
  w: number;
  h: number;
}
