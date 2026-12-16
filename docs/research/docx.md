# DOCX research: how ONLYOFFICE does word processing, and what snx-office should do

Sources studied (read for architecture only; AGPL, nothing copied): `sdkjs/word` (Editor, Drawing, Paragraph
recalculation, Table recalculation, Numbering, Styles, History), `sdkjs/common` (libfont, text input, Overlay,
cache manager, Drawings) and `web-apps/apps/documenteditor` (toolbar, status bar, panels). This file describes the
ideas in our own words and maps them onto `docs/superpowers/specs/2026-12-15-snx-office-design.md`.

---

## 1. Architecture overview (ONLYOFFICE)

Their editor has four layers that do not know much about each other:

1. **Logic document (model + layout state together).** A tree: the document holds an ordered list of *block
   elements* (paragraphs, tables, block content controls). A paragraph holds *inline containers* (runs, hyperlinks,
   fields, inline content controls, math), and a run holds *items* (one per character, space, tab, break, inline
   drawing, paragraph mark, page-number field...). Tables hold rows → cells, and every cell owns a nested
   "document content" (the same block list type as the body), so paragraphs-in-cells reuse every algorithm.
   Headers, footers, footnotes and text boxes are also nested document contents.
   Layout results are stored *on the model nodes themselves*: each paragraph keeps its lines, each line keeps its
   ranges (horizontal segments, more than one only when text wraps around a floating object), and each page
   fragment of a paragraph keeps its bounds. Runs keep a compact per-line array of start/end indexes into their
   items rather than objects, so re-layout allocates very little.
2. **Recalculation engine ("Recalculate").** Turns the model into pages. It is resumable: the state of a long
   layout pass (page index, section, column, start element) is kept in one object so the pass can stop and
   continue later on a timer.
3. **Drawing document (view).** Knows page sizes in millimetres, zoom, which pages are visible, scroll position,
   and owns per-page cached bitmaps. It asks the logic document to "draw page N into this graphics context".
4. **Graphics abstraction.** A drawing API in page millimetre coordinates with a pluggable back end: screen canvas,
   PDF/print writer, thumbnail renderer. Same drawing code produces screen, print and PDF export.

Text input goes through a hidden textarea (focus target) that receives keyboard, `input` and IME composition events
and forwards them to the logic document. The caret is a separate tiny element / overlay, not part of the page bitmap.

Their fonts are not the browser's: they ship font files, rasterize and measure glyphs with a FreeType + HarfBuzz
engine compiled to WebAssembly. That is how measuring is exact and identical on every machine. We cannot afford that
(no deps, no font shipping); see section 4 for our substitute.

They also convert DOCX to an internal binary format on the server before the browser opens it. We parse OOXML in the
browser, so parse speed is our responsibility (section 3).

## 2. How they achieve performance

**a. Two fast paths before any real re-layout.** After every edit the changes recorded since the last layout are
inspected:
- *Fast range:* if every change touched one run and only "simple" content (characters added/removed, no breaks, no
  drawings), only the affected line segment plus its neighbours (previous and next non-empty segment, because a
  deleted character or added space can pull a word back up) are re-laid out. If the line count and paragraph bounds
  are unchanged, only that page is repainted. This is the typing path and is O(line), not O(document).
- *Fast paragraph:* if all changes are confined to paragraphs and are "paragraph-simple", each touched paragraph is
  re-laid out alone; if it still occupies the same number of pages (they handle the 1- and 2-page cases), has the
  same bounds and the same "end state" (e.g. trailing page break, numbering counters, field state), only those pages
  repaint.
- Both fast paths are disabled in situations where locality is a lie: header/footer content, autofit tables,
  table header rows, auto-sized text boxes, a line pushed down by wrapping, a section-break paragraph, frames.

**b. Incremental full re-layout from the first affected page.** Otherwise they find the earliest changed block,
step back over preceding "keep with next" paragraphs (at most one page back), and restart layout at the start of
*the page containing it*, reusing all earlier pages untouched.

**c. Time-sliced layout.** The first couple of pages from the start point are laid out synchronously (so the screen
the user is looking at is right immediately). After that the pass checks a clock: when about 10 ms have elapsed (or
~50 pages done) it yields with a timer and resumes on the next tick. A new edit cancels a running pass only if it
starts earlier than where the pass currently is. Page count and scrollbar grow as pages arrive. Word/page statistics
are also computed incrementally on timers.

**d. Convergence / reuse of old pages.** While re-laying out after a header/footer change, if a page's main content
starts at the same element as before and nothing upstream changed, the old page object is kept and layout jumps
ahead. (We should generalise: when a re-laid-out page starts at the same block *and* same line as the previous layout
and the block was not dirty, stop — everything below is identical except page numbers.)

**e. Page bitmap cache + visible-range rendering.** Only pages in the visible range are rendered. Each visible
page is drawn once into an off-screen canvas at the current zoom × devicePixelRatio; scrolling just blits cached
bitmaps. Pages scrolled off are released back into a pool of canvases keyed by size (reused instead of reallocated;
unused entries evicted). An edit marks only the changed page(s) for repaint. Canvas size is clamped for huge zooms.

**f. Overlay layer.** Selection highlight, caret, search hits, table-resize tracks, drag previews draw on a separate
overlay canvas/element above the cached pages, so moving the caret or extending a selection never re-renders page
content. Caret blink toggles visibility of one element on a 500 ms interval.

**g. Property caching.** Every paragraph caches its *compiled* properties (defaults + styles + numbering + direct),
every run caches its compiled text properties, both behind a "dirty" flag invalidated when a style or the node
changes. Identical text-property objects are interned (shared via a content hash). Glyph widths are cached per font.

**h. Lightweight history.** Each user action is one history *point* containing small, typed, reversible change
records (add items to run at pos, remove items, set bold, split paragraph...). The same records drive undo/redo,
co-editing serialization, *and* recalculation scope (each record knows which paragraph/page it dirties), which is
what makes the fast paths in (a) possible. Consecutive property changes of the same kind on the same object merge.

## 3. Our approach (canvas vs DOM, and what we emulate)

Our design doc picked "DOM-based docx pages". Keep the decision, but **never let the browser lay out the document**:
a contenteditable/flow approach cannot paginate a 300-page document quickly or match Word line breaks. Recommended:

- **Own layout engine** (pure TS, no DOM): model → pages → lines → positioned fragments, in twips/px, with
  measurement via a cached canvas `measureText`. Layout output is plain data (page list, line boxes with x/y and run
  fragments with x offsets and widths).
- **Renderer: absolutely positioned DOM per visible page.** Each page is a fixed-size div; each line is an
  absolutely positioned div whose fragments are spans with `white-space: pre` and explicit `left`. Because we
  position every fragment ourselves, browser shaping differences can only affect sub-word kerning, not line
  breaks. Justified lines: position each word fragment (or set `word-spacing` per line). Pages outside the viewport
  (± 1 page) are placeholders of the right height; their DOM is dropped. This keeps text selectable for
  accessibility/find, gives crisp text at any zoom, and printing works by rendering all pages into a print container.
- Keep a **renderer interface** (drawPage(page, target)) so a canvas back end can be added later if DOM node count
  ever becomes the bottleneck (ONLYOFFICE-style bitmap cache). Pages are independent, so this swap is local.
- **Overlay** div per page for caret and selection rectangles (computed from layout data, not DOM Ranges).
  Caret/selection moves touch only the overlay.
- **Hidden textarea** for input/IME/clipboard, positioned at the caret so IME candidate windows appear in place.

Perf plan mapped to budgets:
- *invoice.docx first page < 1 s:* unzip with fflate (only document.xml, styles, numbering, theme, settings,
  rels eagerly; header/footer parts on demand, images decoded lazily as object URLs), parse, lay out page 1–2
  synchronously, paint, then continue layout in ~8 ms slices via `requestIdleCallback`/`setTimeout` (MessageChannel
  is better than setTimeout clamping). Report page count as it grows.
- *Keystroke < 16 ms:* (1) mutate model, (2) re-break only the edited paragraph (fast-paragraph path); if its
  height is unchanged, repaint only the lines that changed on that page; (3) otherwise re-layout from that
  paragraph's page and stop when converged (section 2d); (4) rAF-coalesce paint. Never walk the whole document per
  keystroke (no full word count, no full numbering recompute — cache counters per paragraph, invalidate forward).
- *Measurement cache:* key = font string (family, size, weight, style) + text; store width. Measure per *word*
  (split at spaces) so cache hit rates are high; character advance arrays only for hit-testing the clicked word,
  computed lazily.
- *Parse:* DOMParser is acceptable for document.xml up to a few MB; for very large bodies a streaming scanner is a
  later optimisation. Do not build the model through DOM APIs per character.

## 4. Data model shape (recommended for src/docx)

- `DocxDocument`: package (OpcPackage), styles, numbering, theme (font scheme + colour scheme), settings
  (default tab stop, compat flags, even/odd headers), sections, body `Block[]`, header/footer stores by rel id,
  footnotes/comments (read-only), media map.
- `Block = Paragraph | Table | RawBlock` (RawBlock: unmodelled XML such as sdt wrappers we flatten or keep raw).
- `Paragraph`: `pPr` (direct props, typed), `styleId`, `numPr`, `inlines: Inline[]`, `sectPr?` (a paragraph that
  ends a section carries it), `raw` (unknown pPr children/attrs for round-trip), plus cached `compiled` props and
  cached `layout` (lines) with a `version` stamp.
- `Inline = Run | Hyperlink(Run[]) | Field(simple/complex, cached result runs) | InlineImage | Break | Tab |
  BookmarkStart/End | RawInline`.
- `Run`: `rPr` (typed direct props), `text: string` (one string, not one object per char — far cheaper than their
  per-character items), `raw` extras.
- `Table`: `tblPr`, `grid: number[]` (twips), `rows: Row{trPr, cells: Cell{tcPr, gridSpan, vMerge, blocks: Block[]}}`.
  Cell content is a `Block[]` so paragraph layout and editing code are reused.
- Positions: `{ path: number[] (block index, then row/cell/block for tables), inline, offset }`. Keep a helper to
  compare/normalise positions. Selections are anchor/focus positions.
- Units: store twips (1/20 pt) and half-points as in the file; convert to CSS px (twips / 15) only in layout.

## 5. Key algorithms to emulate (conceptual)

1. **Property resolution (compile).** Paragraph: document defaults (`docDefaults/pPrDefault`) → table style
   conditional formatting if inside a table → paragraph style chain (walk `basedOn` root-first, guard against
   cycles) → numbering level `pPr` (indent comes from numbering unless the paragraph/style overrides it) → direct
   `pPr`. Run: `rPrDefault` → table style → paragraph style's `rPr` → character style chain (`rStyle`) → direct `rPr`.
   Cache the result per paragraph/run, invalidate on edit or style change.
2. **Line breaking.** Walk the paragraph's text as a sequence of *break opportunities* (after spaces, after hyphens,
   CJK between characters, before/after inline objects). Greedy fill: accumulate word widths until the next word
   overflows the available width (page width − indents, first-line / hanging indent on line 1, minus numbering
   label); trailing spaces do not count toward overflow. A single word wider than the line is broken by characters.
   Tabs: next tab stop after the current x (custom stops from pPr, else default stops every `defaultTabStop`);
   right/centre/decimal tabs need the width of the following segment, so resolve them lazily at end of segment.
3. **Line metrics.** Line ascent/descent = max over fragments of font ascent/descent (from canvas
   `fontBoundingBoxAscent/Descent` of the actual font) and inline image heights. Line height rule: `auto` →
   natural height × (line/240); `atLeast` → max(natural, value); `exact` → value (clip, baseline placed from top
   using ascent proportion). Empty line takes the paragraph mark's font metrics.
4. **Paragraph placement / pagination.** y = previous bottom + spaceAfter(prev) + spaceBefore(this) (Word sums them;
   `contextualSpacing` suppresses both between same-style paragraphs). Spacing-before is dropped at the top of a page
   except on the first page of a section or after an explicit page break. Respect `pageBreakBefore`, `keepNext`
   (chain the paragraph with the next one's first lines — if the chain doesn't fit, move it; cap at one page to avoid
   infinite loops), `keepLines` (whole paragraph on one page if it fits), widow/orphan control (default on: at
   least 2 lines on each side of a split), explicit page/column breaks, section breaks (nextPage/continuous/
   evenPage/oddPage), page size/orientation/margins per section, columns (later).
5. **Header/footer per page.** Pick first/even/default per section (`titlePg`, `evenAndOddHeaders`), inherit from the
   previous section when missing. Lay out header/footer before body: if the header is taller than the top margin the
   body starts lower (Word pushes body down). PAGE / NUMPAGES fields render from the page index; NUMPAGES may change
   after layout finishes → re-render header only, not re-layout body.
6. **Numbering.** Counter state is per *abstractNum* (not per numId), per level. Walking paragraphs in order:
   a paragraph at level L increments counter L and resets deeper levels whose `lvlRestart` allows it; a `num` with
   `lvlOverride/startOverride` restarts its own sequence the first time it is used. Label text from `lvlText`
   (`%1.%2.`) with each level's `numFmt` (decimal, lower/upperLetter, lower/upperRoman, bullet, decimalZero, ...).
   Label followed by tab (to the hanging indent/next stop), space or nothing (`suff`). Cache counters per paragraph;
   an edit invalidates from that paragraph forward only for the affected abstractNum.
7. **Tables.** Compute column widths: fixed layout → `tblGrid` scaled to table width; autofit → per-cell min
   (longest word) / max (unbroken content) widths, distribute extra proportionally, respecting preferred widths
   (dxa / pct / auto). Rows: lay out each cell's blocks at its width, row height = max(cell heights, trHeight rule).
   Vertical merges: the restarting cell spans rows; its content height is distributed at the last merged row.
   Row splitting across pages (unless `cantSplit`), repeat header rows (`tblHeader`) on each page. Border conflict
   resolution: cell borders override table borders; between adjacent cells the heavier/higher-priority border wins;
   `insideH/insideV` apply to interior edges. Table style conditional formatting (firstRow, lastRow, banded rows/
   cols, firstCol...) toggled by `tblLook`.
8. **Hit testing.** Point → page (binary search on page tops) → line (binary search on line y) → fragment → char via
   cached prefix-width array of that fragment. Reverse (position → x/y) uses the same structures; store per line
   the model position range it covers.
9. **Editing operations** as small reversible commands on the model, each returning the earliest dirty block:
   insertText, deleteRange (may merge paragraphs / cross cells), splitParagraph, setRunProps over range (splits runs at
   boundaries, merges identical adjacent runs afterwards), setParaProps, toggleList, insert/delete table row/col,
   insertImage, insertPageBreak. Typing into the same run merges into one undo step (core UndoManager `mergeKey`).
10. **IME / composition.** On compositionstart remember position; on each update replace the provisional text in the
    model (no undo entry) and re-layout fast-path; on end commit as one undoable insert.

## 6. Feature list (from their UI) mapped to our checklist

Their document editor toolbar tabs: **Home** (save, print, undo/redo, cut/copy/paste, format painter, font family,
size, grow/shrink, change case, B/I/U/S, sup/sub, highlight, font colour, clear formatting, bullets, numbering,
multilevel list, indent −/+, line spacing, text direction, align L/C/R/J, show non-printing marks, paragraph shading,
borders, style gallery, find/replace, select all), **Insert** (blank page/page break, table, image, shape, SmartArt,
chart, text box, text art, drop cap, equation, symbol, content controls, hyperlink, header/footer, page number,
footnote, comment, date/time, bookmark), **Layout** (margins, orientation, size, columns, line numbers, hyphenation,
breaks, indent/spacing spinners, arrange/wrap/align/group images, watermark), **References** (table of contents
insert/update, footnotes, captions, cross reference, table of figures, bookmarks), **Collaboration/Review** (track
changes, comments, compare), **View** (navigation pane/outline, zoom, rulers, dark mode). Status bar: page X of Y,
word count / statistics, language, track-changes toggle, zoom slider and fit-width/fit-page. Left panel: search,
comments, navigation (headings), page thumbnails. Right panel: context settings (paragraph, table, image, header).

**Must (v1, matches the design doc DOCX checklist)**
- Pagination with sections, page size/orientation/margins; headers/footers (first/even/default) incl. PAGE/NUMPAGES.
- Paragraph: alignment (incl. justify), left/right/first-line/hanging indents, spacing before/after, line spacing
  (auto/atLeast/exact), keepNext/keepLines/pageBreakBefore/widow control, page breaks, tabs (custom + default).
- Run: bold, italic, underline (single at least; render double/dotted as available), strike, sub/superscript,
  font family/size, colour (incl. theme colours), highlight, caps/smallCaps (render).
- Styles: docDefaults, basedOn chains, paragraph + character styles, headings; style picker (Normal, Heading 1–6,
  Title, Subtitle, Quote, List Paragraph, plus document styles).
- Lists: numbering.xml rendering, restarts/overrides, toggle bullets/numbering, indent level with Tab/Shift+Tab.
- Tables: grid, gridSpan, vMerge, borders, shading, widths, cell margins, header rows; insert/delete row/col,
  insert table.
- Inline images (drawing/inline with blip), hyperlinks (open with Ctrl+click, insert/edit dialog).
- Editing: caret, mouse/shift/keyboard selection, double-click word, triple-click paragraph, typing, IME,
  Backspace/Delete, Enter (split, continue list, empty list item ends list), Shift+Enter line break, Ctrl+Enter page
  break, Home/End/Ctrl+arrows/PageUp/Down, formatting shortcuts (Ctrl+B/I/U, Ctrl+E/L/R/J, Ctrl+]/[), clipboard
  plain + HTML in/out (paste from Word/Google Docs HTML), find & replace, undo/redo, zoom (fit width/page), print,
  word/page count, save DOCX, export HTML and PDF (via print).
- Track changes and comments: render read-only (ins underline/colour, del strike, comment highlight + side list).

**Should (next)** format painter, clear formatting, change case, paragraph borders/shading, show non-printing marks,
multilevel list picker, line-spacing presets dropdown, navigation pane (headings), page thumbnails, ruler with indent
handles, table cell merge/split, table properties dialog, image resize handles, floating images (anchor, square/
top-bottom wrap), footnotes/endnotes render, TOC render + update, columns, fields (DATE, REF), dark mode.

**Later** shapes/text boxes/SmartArt/charts (render-only first), equations (OMML), content controls/forms, track
changes editing (accept/reject), comment authoring, compare, mail merge, hyphenation, line numbers, watermarks,
spell check, RTL/bidi, vertical text, drop caps, co-editing.

## 7. OOXML pitfalls we must handle

- **Style inheritance order** as in 5.1. `docDefaults` applies first; the default paragraph style (w:default="1",
  usually Normal) applies to paragraphs with no pStyle; the default *table* style's pPr must not be confused with
  Normal. Character styles never carry pPr.
- **Toggle properties** (b, i, caps, smallCaps, strike, dstrike, vanish, emboss...): in style chains they *toggle*
  (XOR) rather than override; direct formatting sets absolutely. `<w:b/>` means on; `w:val="0"/"false"/"off"` off.
- **Booleans and enums** accept `true/false/1/0/on/off`. Sizes are half-points (`sz=24` = 12 pt); `szCs` for
  complex script. Spacing in twips; `line` in 240ths for auto.
- **Fonts**: `rFonts` has ascii/hAnsi/eastAsia/cs slots plus `*Theme` variants (`minorHAnsi` etc.) resolved through
  theme1.xml's font scheme; the character's script picks the slot. Missing fonts need a fallback map (Calibri →
  Carlito/Arial, Cambria → Caladea/Georgia, Times New Roman → serif...) and metric-compatible substitutes so line
  breaks stay close to Word.
- **Theme colours**: `w:color themeColor="accent1" themeShade/themeTint` → apply shade/tint in HSL/linear per spec;
  `auto` colour means black, or white on dark shading. Highlight uses a fixed 16-name palette; `w:shd` fill is
  separate from highlight.
- **Numbering**: numId → abstractNumId indirection; counters per abstractNum; `numStyleLink/styleLink`; numId 0 means
  "no numbering" (removes inherited list); `ilvl` from paragraph or style; `lvlOverride/startOverride`; `isLgl`;
  label font from the level's rPr, not the paragraph's runs; bullet glyphs in Symbol/Wingdings need mapping
  (private-use code points F0xx → Unicode equivalents).
- **Sections**: the body's final `sectPr` is a child of `w:body`; other sections end at the paragraph whose pPr holds
  a `sectPr`. Header/footer references inherit from the previous section when absent. `titlePg` gates first-page
  header; even headers require settings `evenAndOddHeaders`.
- **Tables**: `tblGrid` may disagree with `tcW`; `gridBefore/gridAfter` skip columns; `vMerge` with no val means
  "continue"; `tblInd`, `jc` for table alignment; cell margins from tblPr `tblCellMar` overridable per cell; width
  type `pct` is fiftieths of a percent (5000 = 100%) in older files, or "50%" strings in newer ones; nested tables.
- **Runs** may contain `w:t` with `xml:space="preserve"` (otherwise leading/trailing spaces are collapsed),
  `w:tab`, `w:br` (type page/column/textWrapping, clear), `w:cr`, `w:noBreakHyphen`, `w:softHyphen`, `w:sym`
  (font + char code), `w:lastRenderedPageBreak` (ignore for layout, keep on save or drop safely).
- **Fields**: simple `fldSimple` and complex `fldChar begin/separate/end` + `instrText` spanning runs and even
  paragraphs; render the cached result between separate/end; PAGE/NUMPAGES recompute. Hyperlinks can be
  `w:hyperlink r:id` (external, via rels) or `w:anchor` (bookmark) or a HYPERLINK field.
- **Structured document tags** (`w:sdt`) wrap blocks, rows, cells or runs; render content, keep wrapper raw on save.
- **Revisions** (`w:ins`, `w:del` with `w:delText`, `w:rPrChange`, `w:pPrChange`) wrap runs; read-only display.
  Do not lose them on save.
- **mc:AlternateContent**: choose `mc:Fallback` or the `Choice` we understand; keep original XML for round-trip.
- **Images**: `wp:inline` extent in EMU (914400 per inch); `wp:anchor` floating positions relative to page/margin/
  column/paragraph with wrap modes; images may be linked (r:link) rather than embedded; also legacy VML `w:pict`.
- **Line height auto** uses the font's line spacing (ascent+descent+lineGap from hhea/OS/2 metrics), e.g. Calibri
  11 pt single spacing ≈ 13.4 pt; using `1.2 × size` will drift pagination.
- **Page-break semantics**: Word ignores spacing-before at page top (see 5.4); a page break inside a run leaves the
  remainder of the paragraph on the next page; an empty paragraph after a page break still occupies a line.
- **Compat settings** (`w:compat`, `compatibilityMode` 14/15) change small behaviours (e.g. pageBreakBefore spacing,
  table cell spacing); default to Word 2013+ (15).
- **Round-trip**: preserve unknown elements/attributes on every modelled node, keep `w:rsid*` optional, keep
  relationships and content types for untouched parts (comments, footnotes, glossary, customXml, people.xml), keep
  `xml:space="preserve"` where spaces are significant, and never re-number existing rel ids.
- **Clipboard HTML from Word** uses `mso-*` styles, `<o:p>` and conditional comments; Google Docs wraps everything in
  a `b` with id `docs-internal-guid`; normalise both. Always also write `text/plain`.

## 8. Recommended module layout for src/docx

All files < ~600 lines; layout and model are pure (no DOM) so they are unit-testable in jsdom.

```
src/docx/
  index.ts                 createDocxEditor(): wires reader → layout → view → editor; OfficeEditor contract
  model/
    types.ts               Block/Paragraph/Run/Table/Section/Style/Numbering types, Position, Selection
    units.ts               twips/half-points/EMU ↔ px/pt, colour helpers (theme tint/shade)
    styles.ts              style table, basedOn resolution, toggle props, compiled-props cache
    numbering.ts           abstractNum/num/overrides, counter engine, label formatting (roman, letters)
    theme.ts               theme fonts/colours from theme1.xml
    positions.ts           position compare/normalise, walking blocks/inlines
  reader/
    read-document.ts       document.xml → body blocks (paragraphs, runs, tables, sdt, fields, revisions)
    read-props.ts          pPr/rPr/tblPr/tcPr/sectPr parsing with raw-extras capture
    read-parts.ts          styles.xml, numbering.xml, settings.xml, headers/footers, rels, media
  writer/
    write-document.ts      model → document.xml (re-emitting raw extras)
    write-props.ts         typed props → XML
    write-package.ts       replace owned parts in OpcPackage, add media/rels/content types
  layout/
    measure.ts             canvas measureText cache, font string builder, font metrics, fallbacks
    line-breaker.ts        paragraph → lines (break opportunities, tabs, justify data)
    paragraph-layout.ts    line metrics, spacing, indents, numbering label placement
    table-layout.ts        grid widths, cell layout, merges, row split, header repeat, borders
    paginator.ts           blocks → pages; sections, keep rules, widow/orphan, breaks; resumable + time sliced
    header-footer.ts       per-page header/footer selection and layout, page fields
    layout-store.ts        page list, dirty tracking, convergence check, position ↔ (page,line,x,y), hit test
  view/
    page-view.ts           virtualised page container (placeholders, IntersectionObserver / scroll math)
    render-page.ts         layout page → absolutely positioned DOM (lines, spans, tables, images)
    overlay.ts             caret + selection rects + search highlights
    docx.css               snx-docx-* classes using theme variables
  editor/
    commands.ts            reversible model edits (insert/delete/split/merge/format/table ops) → dirty range
    input.ts               hidden textarea: keydown, beforeinput/input, composition, focus
    selection.ts           mouse/keyboard selection, word/paragraph selection, navigation keys
    clipboard.ts           copy/cut/paste: model ↔ HTML/plain (Word/Google Docs HTML normalisation)
    toolbar.ts             toolbar items via core Toolbar, state sync from selection
    find.ts                find/replace over model text, highlight via overlay
    dialogs.ts             hyperlink, table insert, page setup (small DOM dialogs)
  export/
    html.ts                model → standalone HTML
    print.ts               render all pages into a print container, @page size per section
```

Build order suggestion: model+reader+writer round-trip tests on fixtures → measure+line-breaker+paginator with
viewer → virtualised rendering (budget test on first page) → caret/selection/hit test → typing with fast path
(keystroke budget test) → formatting/styles/lists → tables editing → clipboard/find/print/export.

## 9. Core changes that may be needed (to request, not to make)

- `UndoManager`: an option to report the dirty range of a command (or accept a generic payload) so the editor knows
  where to restart layout after undo/redo; alternatively the docx editor wraps commands itself (no core change).
- `Toolbar`: dropdown/split-button and a font-size combo (editable select) are needed for a Word-class toolbar.
- A shared idle/time-slice scheduler helper (`scheduleSlices(fn, budgetMs)`) would serve docx layout and xlsx recalc.
