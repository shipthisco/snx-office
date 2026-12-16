# XLSX + formula engine — research notes (ONLYOFFICE study)

Scope: how ONLYOFFICE's spreadsheet editor (sdkjs/cell + web-apps/spreadsheeteditor) is organised and why it
is fast, rewritten as concepts we can implement ourselves. ONLYOFFICE is AGPL: nothing here is code, a
paraphrase of code, or a list of their identifiers. Read alongside
`docs/superpowers/specs/2026-12-15-snx-office-design.md` and `src/formula/types.ts`.

---

## 1. Architecture overview (what they do)

Three layers, strictly separated:

1. **Model** — workbook, sheets, cell storage, styles, merges, hidden rows/cols, defined names, tables,
   autofilters, conditional formats, comments, hyperlinks, drawings. Knows nothing about pixels.
2. **Formula subsystem** — tokenizer/parser that turns formula text into a postfix (RPN) token list, a
   function library split by category, and a workbook-wide *dependency graph* that listens to cells and
   ranges and marks formulas dirty. Shared by the model; no DOM.
3. **View** — one workbook view owning several stacked canvases, and a worksheet view per sheet that
   keeps row/column geometry, a text-metrics cache, the visible range, and draws grid, cells, borders,
   selection, headers. A canvas-based in-cell editor sits on top. The chrome (toolbar, formula bar, sheet
   tabs, status bar, dialogs) is ordinary DOM built by the separate web-apps project.

Important difference from us: ONLYOFFICE never parses OOXML in the browser. A C++ server converts
XLSX into their own binary stream first. We parse XLSX client-side, so our reader speed matters much more
than theirs did, and every OOXML quirk listed in §6 is ours to handle in TypeScript.

Edits all go through one "history" layer: every model mutation records an undo item (old/new value,
range, type), points are grouped per user action, and the view is told which ranges changed so it can
invalidate caches for just those rows.

---

## 2. How they get performance

### 2.1 Cell storage: columnar, packed, flyweight
- Each column owns a growable binary buffer of fixed-size records, one record per row, indexed by
  `row - firstAllocatedRow`. The record packs a few flag bits (has value, value type, has formula), an
  index into a workbook-level formula table, and either a float64 number or an index into a string table.
  The buffer grows by ×1.5 in either direction (rows above the first allocated row shift the base).
- There is no long-lived object per cell. When code needs a "cell", a reusable temporary cell object is
  filled from the buffer, handed to a callback, and written back only if modified. This keeps memory flat
  and GC quiet on 100k+ row sheets.
- Iteration over a range is column-major over allocated rows only ("for each non-empty"), which is what
  makes SUM(A:A), sort, and autofilter scans cheap.
- **Direct cell styles live in a separate per-column run-length structure**: sorted, non-overlapping
  `[r1..r2] → styleIndex` runs, with adjacent equal runs merged and a remembered cursor so monotone
  top-to-bottom lookups are O(1) amortised. Formatting a whole column of 100k rows is one run, not 100k
  writes. Styles themselves are interned (deduplicated) in a workbook cache and cells refer to an index.
- Row and column properties (height, width, hidden, custom flag, outline level, row/col default style)
  are stored separately, also sparse.

**Emulate:** per-column typed-array storage (Float64Array values + Int32Array string/formula/style ids +
Uint8Array type tags) with lazy columns, or a `Map<row, …>` per column for sparse sheets. No per-cell
objects. Style runs per column. Interned strings and interned style records.

### 2.2 Grid virtualization on canvas
- Only the visible range is ever drawn. Visible rows/cols are found by walking from the first visible
  index adding sizes until the viewport is full (cheap because a screen holds ~50 rows).
- Row tops / column lefts are cached in an array that is only materialised up to the last *touched*
  index; everything beyond is computed arithmetically as `lastKnownEnd + defaultSize × n`. Column
  positions recompute only from the first changed index forward (a "dirty from" marker).
- **Scrolling blits**: on scroll they copy the still-valid part of the canvas onto itself shifted by the
  scroll delta (drawImage of the canvas onto itself) and repaint only the newly exposed strip plus the
  headers. This is the single biggest reason scrolling is smooth.
- Separate canvases stacked: main content, a selection/overlay layer, and graphic-object layers. Moving
  the selection redraws only the overlay; typing in a cell redraws only the editor canvas.
- All coordinates are multiplied by devicePixelRatio and zoom; lines are snapped to half pixels.
- Repaints are coalesced: model events mark ranges dirty, and the draw happens once per action, not once
  per changed cell.

**Emulate:** canvas grid, prefix-sum arrays with sparse overrides + binary search for y→row, self-blit on
scroll, separate overlay canvas for selection/fill-handle/formula-range highlights, rAF-coalesced paint.

### 2.3 Text-metrics cache in sectors
- Formatting a value (number format → display string, font, alignment, wrap, measured width/height) is
  the expensive part of drawing. They cache it per cell, grouped into **sectors of 64 rows**. When a
  sector first becomes visible they format+measure every non-empty cell in it once; later frames only
  read the cache.
- Model change events invalidate only the sectors covering the changed range.
- Measuring wrapped text in a sector may change auto-fit row heights; after a sector is prepared they
  recompute row positions and the visible range (that is how auto row height stays lazy: rows nobody has
  scrolled to never get measured).
- Text overflow: unwrapped left/right-aligned text spills into adjacent *empty* cells; the cache records
  how far, so drawing a row knows which neighbour cells to skip borders/fill text for.

**Emulate:** `Map<sectorIndex, SectorCache>` with formatted string, colour, alignment, measured width,
overflow extents; measure text via a per-font width cache (`font + string → width`), invalidate by range.

### 2.4 Incremental recalculation
- The dependency graph is keyed by *listened areas*, not by formula→cell edges. Single-cell references
  go into a hash keyed by packed (row, col). Range references go into an area map; for broadcast, the
  areas are kept in four sorted lists (by top edge, bottom edge, etc.) so a set of changed cells is
  swept against them in sorted order instead of testing every range.
- An edit marks the cell "changed". A recalc pass broadcasts changes → listeners (formulas) are marked
  dirty transitively → dirty formulas are evaluated, each pulling its inputs and evaluating dirty
  precedents first (pull-based, depth-first, with an "in calculation" flag to detect cycles).
- A lock counter lets bulk operations (paste, fill, sort, open) suspend recalc and run it once at the end.
- **Shared formulas** (one formula filled down a column) are stored and parsed once; the group listens
  to its areas as a group and tracks which sub-box actually changed, so editing one input in a 100k-row
  column dirties only the affected rows.
- Volatile functions (NOW, TODAY, RAND, OFFSET, INDIRECT) register in a volatile set that is dirtied on
  every recalc.
- Formulas are parsed lazily: a formula cell is put on a "build" list and only parsed and wired into the
  graph when a recalc starts or its value is requested. On open the cached values from the file are
  displayed as-is; nothing is recalculated unless an input changes (or the file requests a full calc).
- Per-recalc **lookup caches**: VLOOKUP/HLOOKUP/MATCH/XLOOKUP and COUNTIF/SUMIF(S)/AVERAGEIF(S)/
  MAXIFS/MINIFS cache an index of the scanned range (value→position map, or sorted keys for approximate
  match) keyed by range + criteria; all such caches are cleared at the end of each recalc pass. This
  turns N lookups over an M-row table from O(N·M) into ~O(N+M).
- IF/IFS/CHOOSE short-circuit: the RPN is annotated with spans for each branch so the untaken branch is
  skipped (unless it contains functions whose side effects matter).
- Iterative calculation (when enabled in the workbook) loops until max iterations / delta; otherwise a
  cycle produces 0 + a warning, like Excel.

### 2.5 Other perf habits worth copying
- Hidden rows are tracked in a dedicated structure so SUBTOTAL/AGGREGATE, status-bar stats and copy
  can skip them without scanning row props.
- Clipboard copies of large ranges are produced lazily and cached until the selection changes.
- Number formats are compiled once per format string and cached (format string → compiled formatter).

---

## 3. Data model shape (concepts)

- **Workbook**: sheets (ordered), shared string table, style table (fonts, fills, borders, numFmts,
  cell formats, named cell styles, dxfs for CF/tables), theme (colour scheme + font scheme), defined
  names (workbook- and sheet-scoped), date system (1900/1904), calc settings, the dependency graph,
  undo history, and the original package parts it did not model.
- **Sheet**: name, visibility (visible/hidden/veryHidden), tab colour, column storage (§2.1), row props,
  column props (stored as spans min..max like the file), default row height / col width, merged cells
  (spatial index: they keep merges in a range tree so "which merge contains (r,c)" is fast), hyperlinks,
  comments, data validations, conditional formats (rules + ranges + priority), autofilter, tables
  (ListObjects with header/total rows and style), sheet view (frozen pane, zoom, selection, gridlines,
  show-zeros, RTL), page setup/print area/headers-footers, drawings (anchors + parts), sparklines, and
  raw XML for everything unmodelled.
- **Cell value types**: number, shared/inline string, rich string (runs), boolean, error, blank; plus an
  optional formula reference and the style index. Dates are numbers with a date format — never a
  separate type in storage.
- **Style resolution order** for drawing a cell (later wins): sheet default → column style → row style
  (only if the row has customFormat) → cell format (which itself derives from its named cell style xf)
  → table style (by region: header/banding/first column…) → conditional formatting dxf. Compile the
  result once per (cell xf, table region, CF hits) and cache.

---

## 4. Algorithms worth emulating (conceptual)

1. **Formula pipeline**: tokenise (handle quoted sheet names, `'It''s'!A1`, string literals with doubled
   quotes, R1C1-free A1 refs, `$` absolutes, whole column/row `A:A`/`3:3`, 3D `Sheet1:Sheet3!A1`, error
   literals, array constants `{1,2;3,4}`, structured refs `Table1[Col]`, `_xlfn.`/`_xlws.` prefixes) →
   shunting-yard to RPN with Excel precedence (`:` `,`(union) ` `(intersection) > unary minus > `%` > `^`
   > `* /` > `+ -` > `&` > comparisons; note unary minus binds tighter than `^`, so `-2^2 = 4`) →
   evaluate the RPN on a value stack. Keep the RPN; it is cheap to shift references in place for
   insert/delete and copy/fill (relative refs re-based, `#REF!` when the target is deleted).
2. **Reference-shift on structural edits**: insert/delete rows/cols walks only formulas whose listened
   areas intersect or lie beyond the edit (the sorted area lists make that a range query), rewrites
   their reference tokens, re-registers listeners, and re-serialises the text lazily.
3. **Dependency broadcast** as in §2.4: single-cell hash + sorted interval lists for areas, dirty
   propagation, pull-based evaluation, cycle detection via "calculating" mark, volatile set, lookup
   caches cleared per pass.
4. **Sort**: build an array of (key values per sort level, original row index) for the range, stable
   sort with Excel's type order — numbers < text (case-insensitive, locale compare) < booleans; errors
   after; blanks always last regardless of direction. Then permute rows as a single history item
   (store the permutation for undo). Refuse when merges of unequal size cross the range. Optional
   header-row detection. Hidden (filtered) rows stay put.
5. **Autofilter**: per column, collect distinct *displayed* values (formatted text) with counts for the
   dropdown, supporting search, "select all", blanks; filters by value list, custom (two conditions with
   AND/OR, text begins/contains, number comparisons), top-10/percent, above/below average, by
   fill/font colour, date groupings (year/month/day tree). Applying a filter = compute row visibility,
   set "filtered-hidden" flags (distinct from user-hidden) in one batch, then a single re-layout.
   Status bar shows "N of M records found".
6. **Number formatting**: parse format into up to four sections (positive; negative; zero; text), each
   with optional `[Color]`, `[condition]`, `[$-locale]`/currency, then tokens: digit placeholders
   `0 # ?`, decimal point, thousands separator (and trailing commas = scale by 1000), `%`, exponent,
   fraction `?/?`, literal text/escaped chars, `_x` (space of width of x), `*x` (repeat fill), `@`,
   date/time tokens (`y m d h s AM/PM`, `[h] [m] [s]` elapsed, sub-second `.000`). The `m` ambiguity
   (month vs minute) is resolved by neighbours (after `h` or before `s` → minutes). "General" shows up
   to ~11 significant chars that fit, switches to scientific, and must round binary noise (display at 15
   significant digits). Built-in format IDs 0–49 exist without being written in styles.xml; ID 14 etc.
   are locale-dependent.
7. **Fill handle**: detect series in the source (numbers with constant step, dates by day/month/year,
   weekday/month names, text with trailing number `Item 1`), otherwise copy; formulas translate relative
   refs; Ctrl toggles copy vs series.
8. **Clipboard**: write three flavours — plain TSV, HTML table with inline styles (so Word/Sheets paste
   well), and an internal rich payload embedded in the HTML (they embed a serialised range; we can embed
   JSON in a `data-` attribute or comment) for lossless paste between our own tabs. On paste prefer the
   internal payload, then HTML (parse `<table>`, honour Excel's `mso-number-format`, `x:num`, colspan/
   rowspan → merges), then text (split on tab/newline, handle quoted fields with embedded newlines).
   Paste values go through the same type detection as typing (numbers, percents, dates in locale,
   leading apostrophe forces text).
9. **Typed input parsing**: one function decides what a typed string becomes: formula (`=`/`+`/`-` prefix
   rules), number with thousands sep, percent (sets % format), currency (sets currency format), date/time
   (sets a date format), boolean, error literal, else text. Applying an implicit format only when the
   cell is still General.
10. **Merges**: an interval/range index; selection expands to fully include any merge it touches; the
    merge draws as one cell (value from top-left, borders from the outer edges), and keyboard navigation
    jumps over it.

---

## 5. User-facing feature set (from web-apps), prioritised against our checklist

Their layout: tabbed ribbon (File, Home, Insert, Draw, Layout, Formula, Data, Pivot, Collaboration,
Protection, View, Plugins), a formula bar (name box with range/name dropdown, fx button, expandable
input), the canvas grid, and a status bar (sheet tab navigation arrows, add sheet, sheet list, tabs with
context menu, filtered-records label, SUM/AVERAGE/COUNT/MIN/MAX of selection, zoom −/+/value).
Home tab order: clipboard (paste/cut/copy, format painter), font family/size/grow/shrink, B I U S,
sub/superscript, font colour, fill colour, borders, vertical align, horizontal align, wrap, orientation,
merge&center, number format dropdown, currency/percent/comma, decimal +/−, insert/delete cells, cell
format, conditional formatting, format as table, cell styles, autosum, fill, clear, sort&filter, find.

**MUST (v1 checklist in the design doc)**
- Sheets: tabs add/rename/delete/reorder/hide/unhide, tab colour (render), context menu.
- Values/types, shared + inline strings, rich text (render runs), booleans, errors.
- Styles: font, fill (solid; patterns approximated), borders (all styles incl. double/dashed), alignment
  h/v, wrap, indent, rotation (basic), number formats (General, number, currency, accounting, date,
  time, percent, fraction, scientific, text, custom).
- Merges; col widths/row heights incl. drag-resize and double-click autofit; hidden rows/cols; freeze
  panes; gridlines toggle.
- Selection model: active cell + list of ranges, whole row/col, select-all corner; keyboard nav incl.
  Ctrl+arrows (data-edge jump), Shift-extend, PageUp/Down, Home/End, Ctrl+Home/End, Tab/Enter wrap
  inside selection.
- Name box + formula bar; in-cell editor (F2, type-to-replace, Esc, Alt+Enter newline, formula ref
  colouring and click-to-insert-reference while editing).
- Formulas + incremental recalc; fill handle; copy/cut/paste (TSV + HTML in/out, internal rich);
  insert/delete rows/cols (shifting formulas, merges, CF ranges, validations, hyperlinks);
  sort (asc/desc + custom multi-level dialog); autofilter (values list, search, text/number custom,
  sort from dropdown); find & replace (within sheet/workbook, match case/whole cell, values/formulas).
- Undo/redo for every action; formatting toolbar; conditional formatting render (cell-is, top/bottom,
  above average, duplicates, text contains, color scales, data bars, icon sets); hyperlinks (click with
  Ctrl, internal locations); comments (indicator triangle + hover popup); charts and images as read-only
  overlays (anchors from drawing parts); status bar stats; zoom; print (render visible sheet/print area to
  a print DOM); CSV export; save XLSX.

**SHOULD (next)**
- Format painter, cell styles gallery, format-as-table (render table styles properly), clear
  (all/formats/contents/comments/hyperlinks), data validation (list dropdown in cell + reject invalid),
  paste special (values/formats/formulas/transpose), function wizard / autocomplete of function names
  with argument tooltip, named range manager, show formulas, remove duplicates, text-to-columns, group/
  outline rows (render +/− and collapse), comments editing, hyperlink insert dialog, page setup (margins,
  orientation, fit-to), sheet protection (honour locked cells in view).

**LATER**
- Pivot tables (preserve only, per non-goals), slicers, sparklines (render), chart editing, goal seek/
  solver, trace precedents/dependents arrows, watch window, data from text/XML, external links, macros,
  co-editing, spellcheck, sheet views, RTL sheets, protected ranges.

---

## 6. OOXML pitfalls they handle that we must too

Values and cells
- `<c>` and `<row>` may omit `r`; positions are then implicit (next column / next row). Cells may appear
  for style only (no `<v>`).
- `t` values: `s` (shared string index), `inlineStr` (text in `<is>`), `str` (formula result string),
  `b`, `e`, `n`/absent, and rarely `d` (ISO 8601 date — convert to serial).
- Shared strings may be rich (`<r>` runs with `<rPr>`); phonetic runs (`<rPh>`, `<phoneticPr>`) must be
  ignored for display. Text uses `_xHHHH_` escapes (e.g. `_x000D_`) and `xml:space="preserve"`.
- Numbers are stored as shortest round-trip text; display must round to 15 significant digits.

Formulas
- `<f t="shared" ref="A2:A100" si="0">` on the master; followers carry only `si` — expand by shifting the
  master's relative refs by the row/col offset. Keep the shared group when saving if unchanged.
- `t="array"` with `ref` (legacy CSE arrays); dynamic arrays use cell metadata (`cm`) and spill; future
  functions are prefixed `_xlfn.` (and `_xlws.`, `_xlpm.` for LAMBDA params) — strip for display, add
  back on save, otherwise Excel shows `#NAME?`.
- `t="dataTable"` (what-if tables) — preserve, don't evaluate.
- Cached `<v>` values must be shown on open without recalculating; `calcPr fullCalcOnLoad="1"` asks for a
  full recalc. Delete `calcChain.xml` (and its rel + content-type) on save when we changed formulas,
  otherwise Excel may report corruption.
- Defined names: `localSheetId` scope; built-ins `_xlnm.Print_Area`, `_xlnm.Print_Titles`,
  `_xlnm._FilterDatabase`; names can be formulas, not just ranges.

Dates
- 1900 system treats 1900 as a leap year: serial 60 is the fictitious 29 Feb 1900; serials ≥ 61 are off
  by one relative to a true calendar; serial 0 displays as "1900-01-00". WEEKDAY etc. must replicate it.
- `workbookPr date1904="1"` switches epoch to 1904-01-01 (offset 1462 days). Our formula `Scalar`
  contract assumes 1900 — the model must convert on read/write or the engine must take the date system.
- Time is the fractional part; avoid JS Date timezone shifts — do date math in UTC or pure arithmetic.

Styles
- `cellXfs[i]` refers to font/fill/border/numFmt ids and an `xfId` into `cellStyleXfs`; the `apply*`
  attributes are inconsistent across producers — Excel effectively uses the cell xf's own ids.
- Built-in numFmt ids are not listed in styles.xml; custom ones start at 164.
- Fill: for `solid` pattern the colour is `fgColor`, not `bgColor`. Pattern fills (gray125 etc.) are
  2 defaults that always occupy fill ids 0 and 1.
- Colours: `rgb` is ARGB; `indexed` uses the 64-entry legacy palette (overridable by `<indexedColors>`;
  64 = system foreground, 65 = system background); `theme` indexes the theme colour scheme where indices
  0/1 and 2/3 are swapped relative to the theme XML order (lt1/dk1, lt2/dk2); `tint` (−1..1) lightens or
  darkens in HSL luminance; `auto`.
- Fonts: theme fonts (`<scheme val="minor">`) resolve via the theme's font scheme. Default font comes from
  font 0 / Normal style and drives the column width unit.
- Column width is in "characters of the max digit width" of the default font: convert with the max digit
  width in px (≈7 px for Calibri 11) including the 5 px padding; missing `<col>` uses
  `sheetFormatPr defaultColWidth`/`baseColWidth`. Row height is in points (default 15 pt = 20 px);
  `customHeight` means don't autofit. `<col min max>` spans must be split/merged when editing one column.
- Borders: diagonal up/down flags; adjacent cells may both declare the shared edge — draw the "stronger"
  one (Excel prefers the right/bottom cell's left/top unless thicker), and merged cells take outer edges.
- dxf (differential formats) for CF and tables contain only overrides; fills in dxf use `bgColor`
  semantics for solid fills (opposite of normal cell fills).

Sheet structure
- Merged cells: only the top-left keeps a value; other cells may still carry styles (borders) that
  matter. Inserting rows inside a merge grows it.
- Frozen panes: `<pane xSplit ySplit topLeftCell state="frozen|frozenSplit|split">` — `split` (non-frozen)
  uses twips, not cell counts.
- Hidden rows/cols vs filtered rows; outline levels/collapsed flags; `veryHidden` sheets must stay hidden.
- Hyperlinks: external via relationship id (`r:id`), internal via `location`; `display` text separate.
- Comments: legacy `commentsN.xml` + a VML drawing for the shapes (must be kept/regenerated on save);
  threaded comments + persons parts in newer files — preserve.
- Drawings: anchors are twoCell/oneCell/absolute in EMU + cell offsets; charts are separate parts.
- Tables: `tableN.xml` with ref, header/total row counts, column names that must match header cells.
- Conditional formatting: rule `priority` across the sheet, `stopIfTrue`, x14 extensions in `<extLst>`
  (data bar extras, icon sets) — keep extLst raw.
- Sheet names: max 31 chars, no `[]:*?/\`, quoting needed in formulas when not a plain identifier.
- Limits: 1,048,576 rows × 16,384 cols; strings ≤ 32,767 chars.

Package
- Content types and rels must be updated when adding/removing sheets; workbook.xml `sheetId` is
  independent of order; `docProps/app.xml` lists sheet titles (Excel tolerates staleness).
- Keep unknown parts/elements (pivot caches, slicers, VBA, custom XML, extLst) verbatim — round-trip rule.

---

## 7. Recommended module breakdown

### src/formula (pure, no DOM)
- `tokenizer.ts` — formula text → tokens (refs, names, numbers, strings, errors, operators, functions,
  array constants, structured refs, `_xlfn.` handling).
- `parser.ts` — tokens → RPN (or compact AST) with precedence/associativity, argument counts.
- `refs.ts` — A1 parsing/formatting, absolute flags, shifting for insert/delete, translate for fill.
- `values.ts` — coercion rules (text↔number, booleans, blanks), comparisons with Excel type order,
  error propagation, range/array value views without copying.
- `evaluator.ts` — RPN interpreter with short-circuit IF/IFS/CHOOSE/IFERROR, implicit intersection.
- `graph.ts` — dependency graph: single-cell hash + sorted interval lists for ranges, shared-group
  listeners, volatile set, dirty propagation, pull evaluation, cycle detection, lock/unlock batching.
- `caches.ts` — per-recalc lookup/criteria caches (exact-match maps, sorted indexes, COUNTIF buckets).
- `criteria.ts` — `">=10"`, `"a*?"`, `"<>"` criteria parsing/matching shared by *IF(S) and autofilter.
- `date.ts` — serial↔Y/M/D with the 1900 bug and 1904 option, weekday, EOMONTH, networkdays.
- `functions/{math,stats,logical,lookup,text,date,financial,info}.ts` + `functions/index.ts` registry
  (name → impl, min/max args, volatile flag, which args are references vs values).
- `engine.ts` — `FormulaEngine` implementing `FormulaEngineApi`.

### src/xlsx
- `model/workbook.ts`, `model/sheet.ts`, `model/cellStore.ts` (columnar typed arrays), `model/styleRuns.ts`,
  `model/axis.ts` (row/col sizes: sparse overrides + prefix sums + binary search, hidden flags),
  `model/merges.ts` (range index), `model/styles.ts` (interned xf records, resolution + cache),
  `model/theme.ts` (theme colours/fonts, tint, indexed palette).
- `io/reader.ts` (orchestrates parts), `io/sheetScanner.ts` (fast streaming scanner of sheetN.xml — no
  DOMParser for sheet data), `io/sharedStrings.ts`, `io/stylesReader.ts`, `io/writer.ts`,
  `io/sheetWriter.ts` (string-builder, chunked), `io/stylesWriter.ts`, `io/rawXml.ts` (preserved bits).
- `format/numfmt.ts` (compile+cache), `format/builtins.ts`, `format/input.ts` (typed-input parsing).
- `view/grid.ts` (canvas orchestration, DPR, zoom, layers), `view/paint.ts` (cells/borders/gridlines for a
  range), `view/textCache.ts` (64-row sectors), `view/headers.ts`, `view/overlay.ts` (selection, fill
  handle, ref highlights), `view/scroll.ts` (virtual scrollbars, self-blit), `view/hit.ts` (x/y → cell,
  resize handles), `view/cf.ts` (conditional-format evaluation for visible cells only), `view/drawings.ts`.
- `edit/selection.ts`, `edit/keyboard.ts`, `edit/cellEditor.ts` (DOM textarea overlay; simpler than a
  canvas editor and gives IME for free), `edit/formulaBar.ts`, `edit/commands.ts` (every mutation as an
  undoable command batch), `edit/clipboard.ts`, `edit/fill.ts`, `edit/sort.ts`, `edit/filter.ts` +
  `ui/filterMenu.ts`, `edit/find.ts`, `edit/structure.ts` (insert/delete rows/cols).
- `ui/toolbar.ts`, `ui/sheetTabs.ts`, `ui/statusBar.ts`, `ui/dialogs/*.ts`, `xlsx.css`, `index.ts`.

### Contract notes for `src/formula/types.ts` (owner of that file should decide)
- `forEachFormula` passing one string per cell forces 100k parses for one filled-down column; let the host
  also report shared-formula groups (master text + ref) so the engine can parse once.
- `getValue(addr)` with an object per call is allocation-heavy for SUM over 100k cells; add a bulk
  `forEachValueInRange(range, fn)` / `getRangeValues` so the model can iterate its typed arrays directly.
- `rebuild()` "computes everything" — on open we should *not* recompute; prefer `rebuild({ compute:
  false })` that trusts cached values and wires the graph lazily, with full calc only on
  `fullCalcOnLoad` or user request.
- Date system: add a 1900/1904 flag on the host, or define that the model always converts to 1900.

### Performance targets mapped
- 100k×10 open < 3 s: streaming sheet scanner straight into typed arrays; no per-cell objects; no
  formula parse or recalc on open; shared strings decoded once.
- 60 fps scroll: self-blit + strip paint, sector text cache, overlay canvas, rAF coalescing.
- < 16 ms keystroke in the cell editor: the DOM editor is independent of the grid; commit triggers one
  incremental recalc + range-scoped cache invalidation + one paint.
