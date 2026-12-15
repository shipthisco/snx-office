# snx-office — design

## Intent
Shipthis needs its own DOCX, XLSX and PDF viewer/editor embedded in shipthis-nx, competitive with
Microsoft Office Online and Zoho, replacing the Office Online iframe (which also ships customer files to
Microsoft). It must be fast — ONLYOFFICE-class — on large files.

ONLYOFFICE (sdkjs, web-apps, core) is studied for architecture only. **No code is copied** (it is AGPL).
Dependencies must be permissive: fflate (MIT), pdfjs-dist (Apache-2.0), pdf-lib (MIT). Everything else is ours.

## Goals
- Open, view, edit and save DOCX and XLSX with high fidelity; round-trip (open → save → reopen in Word/Excel) without loss of what we don't understand.
- View PDF; search, thumbnails, outline, zoom, rotate, print; annotate (highlight, underline, strike, ink, text note, free text, shapes); fill AcroForms; save with annotations/forms baked into the PDF.
- One host contract (`OfficeEditor`, src/core/types.ts), one web component `<snx-office>`.
- View-only mode (`mode="view"`) for every kind.

## Non-goals (v1)
- Real-time co-editing, PPTX, DOC/XLS binary formats, macros, pivot tables (preserve on save, don't edit), chart editing (render only).

## Anti-goals
- Anything that fails on a 100k-row sheet or a 300-page PDF; a viewer that drops document parts it does not understand on save; GPL/AGPL code.

## Architecture (approach chosen: own model + renderers, framework-agnostic TS)
Considered: (a) wrapping ONLYOFFICE Document Server — AGPL + server dependency, rejected; (b) contenteditable HTML
editor (docx→HTML→docx) — loses fidelity and pagination, rejected; (c) **own document models, OOXML readers/writers,
and renderers**, canvas where scale demands it (sheet grid), DOM where text editing/accessibility benefit (docx pages),
pdf.js for PDF raster/text. Chosen: (c).

```
src/core      shared contract, Emitter, UndoManager, OpcPackage (zip), XML helpers, Toolbar, theme.css  (DONE — reuse, extend carefully)
src/shell     <snx-office> element, detectKind, openDocument() with lazy per-kind chunks             (DONE)
src/formula   formula engine: tokenizer, parser → AST, evaluator, dependency graph, 300+ functions   (pure, no DOM)
src/xlsx      model, reader, writer, number formats, canvas grid, editing UI                          (exports createXlsxEditor)
src/docx      model, reader, writer, layout/pagination, renderer, editor                              (exports createDocxEditor)
src/pdf       pdf.js viewer, annotations, forms, save via pdf-lib                                     (exports createPdfEditor)
```
Each module's `index.ts` exports `create<Kind>Editor(host: HTMLElement, options: EditorOptions): OfficeEditor`.
The host element already has class `snx-office` and `data-mode`. Editors build toolbar (core/Toolbar), surface, and status bar inside it.

### Round-trip rule
Readers keep the original `OpcPackage`. Writers replace only the parts they own (document.xml / sheetN.xml,
sharedStrings, styles) and keep every other part and unknown XML elements/attributes they did not model
(store them as raw XML strings on the model node and re-emit them).

## Performance budgets (tested)
- xlsx: open fixtures/big.xlsx (100k×10) and paint first screen < 3 s in Chromium; scroll at 60 fps — the grid
  draws only visible cells on a canvas (devicePixelRatio aware), row/col offsets via prefix sums / binary search;
  sparse cell storage (Map per row or columnar); formula recalculation incremental via dependency graph, not full.
  Parse sheet XML with a streaming/regex-free fast scanner, not DOMParser, for large sheets.
- pdf: fixtures/big.pdf (300 pages) first page < 1 s; pages render lazily via IntersectionObserver, off-screen
  canvases released; pdf.js worker enabled; thumbnails lazy.
- docx: invoice.docx first page < 1 s; layout is incremental (re-layout from the edited paragraph forward); pages
  outside the viewport are virtualized (placeholder of correct height); text measurement cached per font+text.
- Keystroke-to-paint < 16 ms for typing in docx and in-cell editing in xlsx on fixture files.

## Feature checklists (v1 must-have)
**XLSX**: multiple sheets (tabs: add, rename, delete, reorder), cell values/types, shared strings, rich text read, styles
(font, fill, border, alignment, wrap, number formats incl. dates/currency/percent/custom), merged cells, column widths/
row heights (resize by drag), hidden rows/cols, freeze panes, selection (cell, range, multi-range, whole row/col),
keyboard navigation (arrows, Tab, Enter, Ctrl+arrows, Shift-extend, PageUp/Down, Home/End), formula bar, in-cell editor,
formulas with recalculation, fill handle (series/copy), copy/cut/paste (TSV + HTML from Excel/Sheets), insert/delete
rows/cols, sort, autofilter, find & replace, undo/redo, formatting toolbar, conditional formatting (render common rules),
hyperlinks, comments (read/show), charts & images (render as read-only overlays where feasible), status bar sum/avg/count,
zoom, print, export CSV, save XLSX.
**Formula**: A1 refs, absolute/relative, ranges, whole col/row, cross-sheet, named ranges, operators incl. & % ^ comparisons,
array basics, errors (#DIV/0! #N/A #NAME? #REF! #VALUE! #NUM! #NULL!), circular detection; functions — math (SUM,
SUMIF(S), SUMPRODUCT, ROUND*, INT, MOD, ABS, POWER, SQRT, PI, RAND...), stats (AVERAGE(IF/IFS), COUNT/COUNTA/COUNTBLANK/
COUNTIF(S), MIN/MAX(IFS), MEDIAN, STDEV, VAR, LARGE, SMALL, RANK), logical (IF, IFS, AND, OR, NOT, XOR, IFERROR, IFNA,
SWITCH), lookup (VLOOKUP, HLOOKUP, XLOOKUP, INDEX, MATCH, XMATCH, CHOOSE, OFFSET, INDIRECT, ROW(S), COLUMN(S)), text
(CONCAT(ENATE), TEXTJOIN, LEFT/RIGHT/MID, LEN, UPPER/LOWER/PROPER, TRIM, SUBSTITUTE, REPLACE, FIND, SEARCH, TEXT,
VALUE, REPT, EXACT), date (DATE, TODAY, NOW, YEAR/MONTH/DAY, WEEKDAY, EDATE, EOMONTH, DATEDIF, NETWORKDAYS, WORKDAY,
DAYS), financial (PMT, FV, PV, NPV, IRR, RATE, NPER), info (ISBLANK, ISNUMBER, ISTEXT, ISERROR, ISNA...).
**DOCX**: paginated layout with page size/margins/sections, headers/footers, paragraphs (alignment, indents, spacing,
line height, keep/page breaks), runs (bold, italic, underline, strike, sub/superscript, font family/size, color, highlight),
styles (styles.xml incl. basedOn inheritance, docDefaults, headings), numbered & bulleted lists (numbering.xml), tables
(grid, merged cells, borders, shading, widths; editing: insert/delete rows/cols), inline images, hyperlinks, page breaks,
tabs; editing — caret, selection (mouse, shift, keyboard, double/triple click), typing, IME, delete/backspace, Enter splits
paragraphs, formatting toolbar, style picker, lists toggle, clipboard (plain + HTML in/out), find & replace, undo/redo, zoom,
print, word/page count in status bar, save DOCX, export PDF (via print) and HTML. Track changes/comments: render read-only.
**PDF**: as in Goals.

## Testing
Vitest unit tests (jsdom) colocated as `*.test.ts`; Playwright e2e in tests/e2e against the demo (`npm run dev`, port 5310)
using fixtures/. Every module round-trips its fixtures in tests. Perf budgets have Playwright tests.

## Calls made by Claude (user may revise)
Repo location/name, TS + web components, permissive deps only, view+edit scope, DOM-based docx pages, canvas grid.
