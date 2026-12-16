/**
 * Plain data types of the workbook model. No behaviour here; see workbook.ts / sheet.ts / styles.ts.
 * Coordinates are 0-based everywhere in the model (row 0 = Excel row 1, col 0 = column A).
 */
import type { Scalar } from '../../formula/types';

export type { Scalar };

/** Cell range, inclusive, 0-based. */
export interface Range {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** OOXML colour: one of rgb (ARGB hex), theme index (+tint), indexed palette entry, or auto. */
export interface Color {
  rgb?: string;
  theme?: number;
  indexed?: number;
  tint?: number;
  auto?: boolean;
}

export type UnderlineStyle = 'single' | 'double' | 'singleAccounting' | 'doubleAccounting' | 'none';

export interface Font {
  name?: string;
  sz?: number;
  b?: boolean;
  i?: boolean;
  u?: UnderlineStyle;
  strike?: boolean;
  color?: Color;
  vertAlign?: 'superscript' | 'subscript' | 'baseline';
  family?: number;
  charset?: number;
  scheme?: 'major' | 'minor' | 'none';
  outline?: boolean;
  shadow?: boolean;
  condense?: boolean;
  extend?: boolean;
}

export interface Fill {
  /** 'none', 'solid', 'gray125', ... For solid fills the visible colour is fg. */
  patternType?: string;
  fg?: Color;
  bg?: Color;
  /** Gradient fills are not modelled: their raw XML is kept and a representative colour exposed. */
  gradient?: { stops: { position: number; color: Color }[]; degree?: number; type?: string };
}

export type BorderStyle =
  | 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double' | 'hair' | 'mediumDashed'
  | 'dashDot' | 'mediumDashDot' | 'dashDotDot' | 'mediumDashDotDot' | 'slantDashDot';

export interface BorderEdge {
  style?: BorderStyle;
  color?: Color;
}

export interface Border {
  left?: BorderEdge;
  right?: BorderEdge;
  top?: BorderEdge;
  bottom?: BorderEdge;
  diagonal?: BorderEdge;
  diagonalUp?: boolean;
  diagonalDown?: boolean;
}

export interface Alignment {
  horizontal?: 'general' | 'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
  vertical?: 'top' | 'center' | 'bottom' | 'justify' | 'distributed';
  wrapText?: boolean;
  shrinkToFit?: boolean;
  indent?: number;
  textRotation?: number;
  readingOrder?: number;
}

export interface Protection {
  locked?: boolean;
  hidden?: boolean;
}

/** A cell format record (cellXfs / cellStyleXfs entry). */
export interface Xf {
  numFmtId: number;
  fontId: number;
  fillId: number;
  borderId: number;
  xfId?: number;
  alignment?: Alignment;
  protection?: Protection;
  quotePrefix?: boolean;
  /** apply* flags as read; written back for fidelity. */
  apply?: Partial<Record<'numberFormat' | 'font' | 'fill' | 'border' | 'alignment' | 'protection', boolean>>;
}

/** Differential format (conditional formatting, tables): overrides only. */
export interface Dxf {
  font?: Font;
  fill?: Fill;
  border?: Border;
  numFmt?: { id: number; code: string };
  alignment?: Alignment;
}

/** Fully resolved style for a cell format index, ready for drawing. Shared objects — do not mutate. */
export interface ResolvedStyle {
  xf: number;
  font: Font;
  fill: Fill;
  border: Border;
  numFmtId: number;
  numFmt: string;
  alignment: Alignment;
  protection: Protection;
  quotePrefix: boolean;
}

/** Partial change applied to a cell format to derive a new (interned) one. */
export interface StylePatch {
  font?: Partial<Font>;
  fill?: Fill | null;
  border?: Partial<Border> | null;
  numFmt?: string;
  alignment?: Partial<Alignment> | null;
  protection?: Partial<Protection>;
}

/** A run of rich text. */
export interface RichRun {
  text: string;
  font?: Font;
}

/** Cell value type tag, as exposed in Cell.t. */
export type CellType = 'n' | 's' | 'b' | 'e' | 'blank';

/** Snapshot of one cell (allocated on request; the store itself keeps no per-cell objects). */
export interface Cell {
  v: Scalar;
  /** Formula text without '='. */
  f?: string;
  /** Cell format index (cellXfs). 0 = default. */
  s: number;
  t: CellType;
  /** Rich text runs when the string value is rich. */
  rich?: RichRun[];
}

export interface RowProps {
  /** Height in points. */
  ht?: number;
  customHeight?: boolean;
  hidden?: boolean;
  /** Row style index (applies when customFormat). */
  s?: number;
  customFormat?: boolean;
  outlineLevel?: number;
  collapsed?: boolean;
}

export interface ColProps {
  /** Width in characters (OOXML unit). */
  width?: number;
  customWidth?: boolean;
  hidden?: boolean;
  style?: number;
  outlineLevel?: number;
  collapsed?: boolean;
  bestFit?: boolean;
}

export interface SheetView {
  /** Frozen rows/cols count (0 = none). */
  frozenRows: number;
  frozenCols: number;
  /** Non-frozen split pane preserved as-is (twips), when present. */
  splitRaw?: string;
  showGridLines: boolean;
  zoom: number;
  activeCell?: string;
  sqref?: string;
  rightToLeft?: boolean;
  /** Original sheetView attributes not modelled above (kept for round-trip). */
  extraAttrs: Record<string, string>;
}

export interface AutoFilter {
  /** A1 range, e.g. "A1:H201". */
  ref: string;
  /** Raw inner XML (filterColumn, sortState) kept verbatim. */
  inner: string;
}

export interface CfValueObject {
  type: string;
  val?: string;
}

export interface CfRule {
  type: string;
  priority: number;
  dxfId?: number;
  operator?: string;
  formulas: string[];
  text?: string;
  timePeriod?: string;
  rank?: number;
  percent?: boolean;
  bottom?: boolean;
  aboveAverage?: boolean;
  equalAverage?: boolean;
  stdDev?: number;
  stopIfTrue?: boolean;
  colorScale?: { cfvo: CfValueObject[]; colors: Color[] };
  dataBar?: { cfvo: CfValueObject[]; color?: Color; showValue?: boolean };
  iconSet?: { iconSet?: string; cfvo: CfValueObject[]; showValue?: boolean; reverse?: boolean };
  /** Original XML; re-emitted when the rule was not edited (set raw = undefined after editing). */
  raw?: string;
}

export interface ConditionalFormat {
  ranges: Range[];
  rules: CfRule[];
  pivot?: boolean;
}

export interface DataValidation {
  ranges: Range[];
  type?: string;
  operator?: string;
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
  showDropDown?: boolean;
  /** Original XML (its sqref is rewritten from `ranges` on save). */
  raw?: string;
}

export interface Hyperlink {
  ref: Range;
  /** External target (URL / file), from the sheet relationships. */
  target?: string;
  /** Internal location, e.g. "Sheet2!A1". */
  location?: string;
  display?: string;
  tooltip?: string;
  /** Relationship id in the original file. */
  rId?: string;
}

export interface Comment {
  row: number;
  col: number;
  author: string;
  text: string;
  rich?: RichRun[];
}

/** A drawing part (images, charts, shapes) referenced by the sheet. Rendering is the view's job. */
export interface DrawingRef {
  rId: string;
  /** Resolved package path, e.g. "xl/drawings/drawing1.xml". */
  path: string;
}

export interface DefinedName {
  name: string;
  /** Reference/formula text without '='. */
  ref: string;
  /** Sheet index when sheet-scoped. */
  localSheetId?: number;
  hidden?: boolean;
  /** Extra attributes (comment, function, ...) kept for round-trip. */
  extraAttrs?: Record<string, string>;
}

export type SheetState = 'visible' | 'hidden' | 'veryHidden';

export interface ThemeColors {
  /** 12 colours in Excel's theme index order: lt1, dk1, lt2, dk2, accent1..6, hlink, folHlink. Hex RRGGBB. */
  colors: string[];
  majorFont: string;
  minorFont: string;
}
