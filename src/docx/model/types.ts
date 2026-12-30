/**
 * DOCX document model.
 *
 * Conventions
 * - Units are kept as in the file: twips (1/20 pt) for lengths, half-points for font sizes, EMU for drawings.
 *   Convert with ./units only at layout time.
 * - Every block (paragraph, table, row, cell, wrapper) has a stable string `id`. Ids survive edits and undo.
 * - Props objects (RunProps, ParaProps, ...) and Inline objects are treated as IMMUTABLE: edits replace them with
 *   new objects and never mutate them in place. This lets readers share identical props between runs, lets caches
 *   key on object identity (WeakMap), and lets undo keep cheap snapshots.
 * - Paragraph / Table carry a `rev` counter bumped by every op that touches them (layout cache key).
 * - Anything we do not model is kept as raw XML (`extras`, RawInline, RawBlock, wrapper before/after strings)
 *   and written back unchanged.
 */
import type { Section } from './doc-types';

/** A child element we do not model, kept verbatim. `name` is the normalised qualified name (e.g. 'w:framePr'). */
export interface RawChild {
  name: string;
  xml: string;
}

/** Attribute bag for elements we pass through without typing (normalised qualified names → value). */
export type AttrBag = Record<string, string>;

export interface ColorVal {
  /** RRGGBB or 'auto'. */
  val?: string;
  themeColor?: string;
  themeTint?: string;
  themeShade?: string;
}

export interface Border {
  val: string;
  /** Eighths of a point. */
  sz?: number;
  /** Points. */
  space?: number;
  color?: string;
  themeColor?: string;
  themeTint?: string;
  themeShade?: string;
  shadow?: boolean;
  frame?: boolean;
}

export interface Shading {
  val?: string;
  color?: string;
  fill?: string;
  themeColor?: string;
  themeTint?: string;
  themeShade?: string;
  themeFill?: string;
  themeFillTint?: string;
  themeFillShade?: string;
}

export interface Fonts {
  ascii?: string;
  hAnsi?: string;
  eastAsia?: string;
  cs?: string;
  asciiTheme?: string;
  hAnsiTheme?: string;
  eastAsiaTheme?: string;
  cstheme?: string;
  hint?: string;
}

export interface Underline {
  val: string;
  color?: string;
  themeColor?: string;
}

export interface Lang {
  val?: string;
  eastAsia?: string;
  bidi?: string;
}

export type VertAlign = 'superscript' | 'subscript' | 'baseline';

/** Direct run properties (w:rPr). Undefined = not specified; booleans keep explicit `false`. */
export interface RunProps {
  rStyle?: string;
  rFonts?: Fonts;
  b?: boolean;
  bCs?: boolean;
  i?: boolean;
  iCs?: boolean;
  caps?: boolean;
  smallCaps?: boolean;
  strike?: boolean;
  dstrike?: boolean;
  outline?: boolean;
  shadow?: boolean;
  emboss?: boolean;
  imprint?: boolean;
  noProof?: boolean;
  vanish?: boolean;
  webHidden?: boolean;
  color?: ColorVal;
  /** Character spacing, twips. */
  spacing?: number;
  /** Horizontal scale, percent. */
  w?: number;
  /** Kerning threshold, half-points. */
  kern?: number;
  /** Raise/lower, half-points. */
  position?: number;
  /** Font size, half-points. */
  sz?: number;
  szCs?: number;
  /** Highlight colour name (yellow, green, ...). */
  highlight?: string;
  u?: Underline;
  bdr?: Border;
  shd?: Shading;
  vertAlign?: VertAlign;
  rtl?: boolean;
  cs?: boolean;
  lang?: Lang;
  extras?: RawChild[];
}

export type Justification = 'left' | 'center' | 'right' | 'both' | 'distribute' | 'start' | 'end' | (string & {});
export type LineRule = 'auto' | 'exact' | 'atLeast';

export interface Indent {
  left?: number;
  right?: number;
  start?: number;
  end?: number;
  firstLine?: number;
  hanging?: number;
  leftChars?: number;
  rightChars?: number;
  firstLineChars?: number;
  hangingChars?: number;
}

export interface Spacing {
  before?: number;
  after?: number;
  /** 240ths of a line when lineRule='auto', else twips. */
  line?: number;
  lineRule?: LineRule;
  beforeAutospacing?: boolean;
  afterAutospacing?: boolean;
  beforeLines?: number;
  afterLines?: number;
}

export interface TabStop {
  val: 'left' | 'center' | 'right' | 'decimal' | 'bar' | 'clear' | 'num' | 'start' | 'end' | (string & {});
  pos: number;
  leader?: string;
}

export interface NumPr {
  /** 0 means "no numbering" (removes numbering inherited from a style). */
  numId?: number;
  ilvl?: number;
}

export interface ParaBorders {
  top?: Border;
  left?: Border;
  bottom?: Border;
  right?: Border;
  between?: Border;
  bar?: Border;
}

/** Direct paragraph properties (w:pPr), excluding sectPr (see Paragraph.section). */
export interface ParaProps {
  styleId?: string;
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  widowControl?: boolean;
  numPr?: NumPr;
  suppressLineNumbers?: boolean;
  borders?: ParaBorders;
  shd?: Shading;
  tabs?: TabStop[];
  bidi?: boolean;
  spacing?: Spacing;
  ind?: Indent;
  contextualSpacing?: boolean;
  jc?: Justification;
  textAlignment?: string;
  outlineLvl?: number;
  /** Paragraph mark run properties. */
  rPr?: RunProps;
  extras?: RawChild[];
}

// ---------------------------------------------------------------- inlines

export interface TextRun {
  type: 'text';
  props: RunProps;
  text: string;
}

export interface TabInline {
  type: 'tab';
  props: RunProps;
}

export interface BreakInline {
  type: 'break';
  props: RunProps;
  kind: 'line' | 'page' | 'column';
  clear?: string;
}

export interface ImageInline {
  type: 'image';
  props: RunProps;
  /** Relationship id in the owning part (absent for newly inserted images until saved). */
  rId?: string;
  /** Package path of the media part, e.g. 'word/media/image1.png'. */
  target?: string;
  /** Size in EMU. */
  cx: number;
  cy: number;
  /** wp:anchor (floating) rather than wp:inline. */
  anchor: boolean;
  name?: string;
  descr?: string;
  /** Original w:drawing XML (re-emitted, patched if size/rId change). */
  xml?: string;
  /** Size when read, to know whether the raw XML must be patched. */
  origCx?: number;
  origCy?: number;
  origRId?: string;
}

export interface HyperlinkInline {
  type: 'hyperlink';
  rId?: string;
  /** Resolved external URL (from rels), or set by the editor for new links. */
  url?: string;
  anchor?: string;
  tooltip?: string;
  /** Other raw attributes of w:hyperlink (history, tgtFrame, ...), as an attribute string. */
  attrs?: string;
  children: Inline[];
  /** See WrapperInline.cut. */
  cut?: boolean;
}

/** A field. Complex fields keep their marker runs raw; `result` is the cached displayed result. */
export interface FieldInline {
  type: 'field';
  simple: boolean;
  /** Field instruction, e.g. 'PAGE', 'NUMPAGES', 'HYPERLINK "x"'. */
  instr: string;
  props: RunProps;
  result: Inline[];
  /** fldSimple: raw attributes other than w:instr. */
  attrs?: string;
  /** Complex field pieces (raw run inlines): begin marker, instruction runs, separate marker, end marker. */
  begin?: RawInline;
  code?: Inline[];
  separate?: RawInline;
  end?: RawInline;
}

export interface BookmarkStartInline {
  type: 'bookmarkStart';
  id: string;
  name: string;
  /** Raw element (keeps colFirst/colLast etc.). */
  xml?: string;
}

export interface BookmarkEndInline {
  type: 'bookmarkEnd';
  id: string;
  xml?: string;
}

/**
 * A wrapper around inlines that we keep but do not edit structurally: tracked changes (w:ins, w:del, w:moveFrom,
 * w:moveTo), inline content controls (w:sdt), w:smartTag, w:customXml, w:dir, w:bdo.
 * `before` = raw XML up to where the children start, `after` = raw XML from where they end.
 */
export interface WrapperInline {
  type: 'wrap';
  /** Normalised qualified name, e.g. 'w:ins', 'w:del', 'w:sdt'. */
  tag: string;
  before: string;
  after: string;
  children: Inline[];
  /** Id of the host's mark this is drawn for: a tag-less wrapper around its quote and the changes in it; none is written to the file. */
  drawn?: string;
  /** Drawing a host's mark cut this off the container before it: one container again when the change goes. */
  cut?: boolean;
}

/**
 * Raw XML we do not model. `inRun` = the XML is run content (written as <w:r>rPr XML</w:r>); otherwise it is a
 * paragraph-level element written as-is. `text` is an optional visible stand-in (e.g. a w:sym character) that the
 * layout may draw; it counts toward paragraph offsets.
 */
export interface RawInline {
  type: 'raw';
  xml: string;
  inRun?: boolean;
  props?: RunProps;
  text?: string;
  /** Complex-field marker kind, when this raw is a fldChar / instrText run. */
  fld?: 'begin' | 'separate' | 'end' | 'instr';
  /** Instruction text for fld === 'instr'. */
  instr?: string;
  /** Footnote / endnote reference ('f:<id>' / 'e:<id>'); `text` holds the displayed mark. */
  note?: string;
}

export type Inline =
  | TextRun
  | TabInline
  | BreakInline
  | ImageInline
  | HyperlinkInline
  | FieldInline
  | BookmarkStartInline
  | BookmarkEndInline
  | WrapperInline
  | RawInline;

// ---------------------------------------------------------------- blocks

export interface Paragraph {
  type: 'p';
  id: string;
  props: ParaProps;
  inlines: Inline[];
  /** Set when this paragraph's mark ends a section (sectPr inside pPr). */
  section?: Section;
  /** Raw attribute string of <w:p ...> (rsids, w14:paraId), kept for unedited round-trip. */
  attrs?: string;
  /** Id of the host's mark this whole paragraph is drawn for (see WrapperInline.drawn). */
  drawn?: string;
  rev: number;
}

export interface Width {
  w: number;
  type: 'dxa' | 'pct' | 'auto' | 'nil' | (string & {});
}

export interface TableBorders {
  top?: Border;
  left?: Border;
  bottom?: Border;
  right?: Border;
  insideH?: Border;
  insideV?: Border;
}

export interface CellMargins {
  top?: Width;
  left?: Width;
  bottom?: Width;
  right?: Width;
}

export interface TableLook {
  firstRow?: boolean;
  lastRow?: boolean;
  firstColumn?: boolean;
  lastColumn?: boolean;
  noHBand?: boolean;
  noVBand?: boolean;
  val?: string;
}

export interface TableProps {
  style?: string;
  w?: Width;
  jc?: string;
  cellSpacing?: Width;
  ind?: Width;
  borders?: TableBorders;
  shd?: Shading;
  layout?: 'fixed' | 'autofit';
  cellMar?: CellMargins;
  look?: TableLook;
  extras?: RawChild[];
}

export interface RowProps {
  gridBefore?: number;
  gridAfter?: number;
  wBefore?: Width;
  wAfter?: Width;
  cantSplit?: boolean;
  height?: { val: number; rule?: 'auto' | 'exact' | 'atLeast' };
  header?: boolean;
  cellSpacing?: Width;
  jc?: string;
  hidden?: boolean;
  extras?: RawChild[];
}

export interface CellBorders extends TableBorders {
  tl2br?: Border;
  tr2bl?: Border;
}

export interface CellProps {
  w?: Width;
  gridSpan?: number;
  hMerge?: 'restart' | 'continue';
  vMerge?: 'restart' | 'continue';
  borders?: CellBorders;
  shd?: Shading;
  noWrap?: boolean;
  mar?: CellMargins;
  textDirection?: string;
  fitText?: boolean;
  vAlign?: 'top' | 'center' | 'bottom' | 'both';
  hideMark?: boolean;
  extras?: RawChild[];
}

/** Raw wrapper XML around a row or cell (e.g. a content control), plus raw XML preceding it. */
export interface RawWrap {
  before: string;
  after: string;
}

export interface TableCell {
  id: string;
  props: CellProps;
  blocks: Block[];
  wrap?: RawWrap;
  /** Raw XML emitted before this cell (bookmarks etc.). */
  lead?: string;
}

export interface TableRow {
  id: string;
  props: RowProps;
  cells: TableCell[];
  attrs?: string;
  /** Raw w:tblPrEx. */
  tblPrEx?: string;
  wrap?: RawWrap;
  lead?: string;
  /** Raw XML after the last cell. */
  tail?: string;
}

export interface Table {
  type: 'tbl';
  id: string;
  props: TableProps;
  /** Grid column widths, twips. */
  grid: number[];
  rows: TableRow[];
  /** Raw XML after the last row (bookmarkEnd etc.). */
  tail?: string;
  /** Raw tblGrid extras (gridChange). */
  gridExtras?: string;
  rev: number;
}

/** Block-level wrapper (content control, customXml) around blocks. */
export interface BlockWrapper {
  type: 'wrap';
  id: string;
  tag: string;
  before: string;
  after: string;
  blocks: Block[];
  rev: number;
}

export interface RawBlock {
  type: 'raw';
  id: string;
  xml: string;
  rev: number;
}

export type Block = Paragraph | Table | BlockWrapper | RawBlock;

/** Anything that owns an ordered block list: the body, a header/footer, a table cell, a block wrapper. */
export interface Container {
  id: string;
  blocks: Block[];
}

export type * from './doc-types';
