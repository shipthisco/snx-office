/** Document-level model types: sections, header/footer parts, styles, numbering, theme, settings, the document. */
import type { AttrBag, Block, CellProps, Container, ParaProps, RawChild, RowProps, RunProps, TableCell, TableProps, TableRow, Table } from './types';

// ---------------------------------------------------------------- sections

export type HeaderFooterType = 'default' | 'first' | 'even';

export interface Section {
  /** nextPage | continuous | evenPage | oddPage | nextColumn. */
  type?: string;
  pgSz?: { w: number; h: number; orient?: 'portrait' | 'landscape'; code?: number };
  pgMar?: { top: number; right: number; bottom: number; left: number; header?: number; footer?: number; gutter?: number };
  cols?: { num?: number; space?: number; equalWidth?: boolean; sep?: boolean; cols?: { w: number; space?: number }[] };
  /** Header/footer part paths per type (e.g. 'word/header1.xml'). Missing types inherit from the previous section. */
  headers: Partial<Record<HeaderFooterType, string>>;
  footers: Partial<Record<HeaderFooterType, string>>;
  titlePg?: boolean;
  pgNumType?: AttrBag;
  docGrid?: AttrBag;
  vAlign?: string;
  /** Raw attribute string of <w:sectPr ...>. */
  attrs?: string;
  extras?: RawChild[];
}

export interface HeaderFooter extends Container {
  /** Part path, also used as container id. */
  id: string;
  kind: 'header' | 'footer';
  /** Original root start tag (keeps namespace declarations); undefined for new parts. */
  rootOpen?: string;
}

// ---------------------------------------------------------------- styles, numbering, theme, settings

export type StyleType = 'paragraph' | 'character' | 'table' | 'numbering';

export interface TableStyleCond {
  /** firstRow, lastRow, firstCol, lastCol, band1Vert, band2Vert, band1Horz, band2Horz, neCell, nwCell, seCell, swCell, wholeTable. */
  type: string;
  pPr?: ParaProps;
  rPr?: RunProps;
  tblPr?: TableProps;
  trPr?: RowProps;
  tcPr?: CellProps;
}

export interface Style {
  id: string;
  type: StyleType;
  name?: string;
  basedOn?: string;
  next?: string;
  link?: string;
  isDefault?: boolean;
  /** UI ordering / visibility hints. */
  uiPriority?: number;
  qFormat?: boolean;
  semiHidden?: boolean;
  pPr?: ParaProps;
  rPr?: RunProps;
  tblPr?: TableProps;
  trPr?: RowProps;
  tcPr?: CellProps;
  conds?: TableStyleCond[];
  /** Original XML of the w:style element; written back unchanged unless `dirty`. */
  raw?: string;
  dirty?: boolean;
}

export interface StyleSheet {
  docDefaults: { rPr?: RunProps; pPr?: ParaProps };
  styles: Map<string, Style>;
  /** Raw XML for docDefaults (written unchanged unless docDefaultsDirty) and latentStyles. */
  docDefaultsRaw?: string;
  docDefaultsDirty?: boolean;
  latentRaw?: string;
  rootOpen?: string;
  /** Any part of the sheet changed: the writer regenerates styles.xml. */
  dirty: boolean;
}

export interface NumLevel {
  ilvl: number;
  start: number;
  numFmt: string;
  lvlText: string;
  lvlJc?: string;
  suff?: 'tab' | 'space' | 'nothing';
  /** Level after which this one restarts (1-based); 0 = never; undefined = after any higher level. */
  lvlRestart?: number;
  isLgl?: boolean;
  pStyle?: string;
  pPr?: ParaProps;
  rPr?: RunProps;
  /** Raw w:lvl XML (unchanged levels are written verbatim). */
  raw?: string;
}

export interface AbstractNum {
  id: number;
  levels: NumLevel[];
  multiLevelType?: string;
  nsid?: string;
  styleLink?: string;
  numStyleLink?: string;
  raw?: string;
  dirty?: boolean;
}

export interface NumOverride {
  ilvl: number;
  startOverride?: number;
  lvl?: NumLevel;
}

export interface Num {
  numId: number;
  abstractNumId: number;
  overrides: NumOverride[];
  raw?: string;
  dirty?: boolean;
}

export interface Numbering {
  abstracts: Map<number, AbstractNum>;
  nums: Map<number, Num>;
  rootOpen?: string;
  /** Raw children we do not model: before the abstract definitions (numPicBullet) and after the nums. */
  extrasRaw?: string;
  tailRaw?: string;
  dirty: boolean;
}

export interface Theme {
  /** Scheme colour name (dk1, lt1, dk2, lt2, accent1..6, hlink, folHlink) → RRGGBB. */
  colors: Record<string, string>;
  majorFont: { latin: string; ea: string; cs: string };
  minorFont: { latin: string; ea: string; cs: string };
}

export interface Settings {
  /** Twips. */
  defaultTabStop: number;
  evenAndOddHeaders: boolean;
  compatMode?: number;
}

export interface Relationship {
  id: string;
  type: string;
  target: string;
  external?: boolean;
}

// ---------------------------------------------------------------- document

export interface DocxDocument {
  /** Original package; never mutated by the writer. */
  pkg: import('../../core/zip').OpcPackage;
  /** Main document part path, usually 'word/document.xml'. */
  mainPart: string;
  body: Container;
  /** Section properties of the last section (w:body/w:sectPr). */
  finalSection: Section;
  /** Raw root start tag of document.xml and anything between it and <w:body> (e.g. w:background). */
  rootOpen?: string;
  bodyPrefix?: string;
  styles: StyleSheet;
  numbering: Numbering;
  theme: Theme;
  settings: Settings;
  headerFooters: Map<string, HeaderFooter>;
  /** Relationships per part path (as read; the writer adds what is new). */
  rels: Map<string, Relationship[]>;
  /** Media added during editing: package path → bytes. */
  media: Map<string, Uint8Array>;
  /** Bumped on every applied op. */
  version: number;
  /** Bumped by ops that can change list numbering (props, split/merge, block insert/remove) — not by typing. */
  listVersion: number;
  /** Part paths whose XML must be regenerated on save (document part, header/footer parts). */
  dirtyParts: Set<string>;
  /** Highest wp:docPr id seen (new drawings use higher ids). */
  maxDocPrId: number;
  /** Highest w:id in the main part; a new tracked change takes the next one. */
  maxRevisionId: number;
  /** Set by the editor: typing and deleting are written as tracked changes by this author. */
  trackAs?: string;
  /** Lookup structures maintained by ops. Not part of the persistent model. */
  index: DocIndex;
  /** Comments read from the comments part (read-only; the part is written back unchanged). */
  comments?: DocComment[];
  /** Footnote / endnote content by id (read-only; displayed at the page bottom / document end, written back unchanged). */
  footnotes?: Map<string, Block[]>;
  endnotes?: Map<string, Block[]>;
}

export interface DocComment {
  id: string;
  author: string;
  initials?: string;
  date?: string;
  /** Plain text of the comment (paragraphs joined by newlines). */
  text: string;
  /** Id of the comment this one replies to (commentsExtended), if known. */
  parent?: string;
}

export interface DocIndex {
  /** Block / row / cell id → object. */
  blocks: Map<string, Block>;
  rows: Map<string, { row: TableRow; table: Table }>;
  cells: Map<string, { cell: TableCell; row: TableRow; table: Table }>;
  /** Block id → the container that holds it. */
  parent: Map<string, Container>;
  /** Container id → container (body, header/footer parts, cells, block wrappers). */
  containers: Map<string, Container>;
  /** Container id → owning block id (cell → table, wrapper → itself) or the part path for root containers. */
  owner: Map<string, string>;
}

/** A caret position: a paragraph id and a character offset (see ./inlines for how offsets count). */
export interface Pos {
  para: string;
  offset: number;
}
