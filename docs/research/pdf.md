# PDF research notes: how ONLYOFFICE's PDF editor works, and what src/pdf should take from it

Sources studied: ONLYOFFICE `sdkjs/pdf` (viewer, document model, annotations, forms, thumbnails, search,
save) and `web-apps/apps/pdfeditor` (UI). Also a quick look at the document and spreadsheet editors' toolbars.
ONLYOFFICE is AGPL. **Everything here is described in our own words, at the level of ideas. Do not copy or
paraphrase their code.** Our stack is pdf.js (rendering, text, annotation and form import) plus pdf-lib
(writing), all in TypeScript we write ourselves.

---

## 1. Their architecture

ONLYOFFICE does not use pdf.js. A C++ PDF engine (based on Poppler/Xpdf) is compiled to WASM, or to asm.js as a
fallback, and the JS layer sits on top of it:

1. **Native file wrapper.** It opens the bytes, answers page count and sizes, rasterises a page at a given pixel
   size into a bitmap, and returns per-page text as a compact binary stream: lines, then glyphs with positions.
   It also returns hyperlinks, the outline, and the info for existing annotations and form fields, including
   their appearance-stream bitmaps. Large CMaps for CJK are a separate binary that is only fetched when a file
   needs it.
2. **Viewer.** It owns the scroll position, zoom and page geometry. It works out which pages are visible, keeps a
   bitmap cache, runs a paint loop, and routes mouse and keyboard input. There is **one viewport-sized canvas**
   for page rasters, plus separate full-viewport canvases for forms/annotations and for the overlay (selection,
   search hits, drag handles). Pages are not DOM elements.
3. **Document model.** It holds per-page info objects. Each has lists of annotations, form widgets and edit-mode
   drawings, plus dirty flags for each layer. The model also holds the field tree, the undo history (one change
   class per property), and co-editing support.
4. **Annotation classes.** There is one class per PDF annotation subtype (note, free text, line, square, circle,
   polygon, polyline, highlight/underline/squiggly/strike, stamp, caret, ink, link, redact). Most shape-like
   annotations reuse the presentation editor's shape engine for hit-testing, moving and resizing.
5. **Form classes.** Text, combo, list, checkbox, radio, push button and signature fields share a base class that
   separates the logical field (name, value, flags, actions, parent/kids) from the widget (page, rect, look).
   They ship a subset of Acrobat's JavaScript form library: number, percent, date, time and "special" formatting,
   keystroke validation, range validation and simple calculations, plus a calculation-order list.
6. **Thumbnails.** A separate control with its own canvas. Thumbnails sit in a virtualised grid of rows
   ("blocks" of N columns), and pages can be dragged to reorder them.
7. **Save.** The JS side does not write a PDF itself. It serialises a **binary change list** and the native
   engine applies it:
   - page operations (delete, move, add, rotate);
   - per edited page, the full set of its annotations and fields;
   - the IDs of deleted original annotations;
   - changed parent fields, the calculation order and any embedded images.
   Pages nobody touched pass through untouched.

The web-apps layer (Backbone/jQuery) is only chrome: toolbar tabs, side panels and dialogs that call the sdkjs API.

## 2. How they get their performance

- **They draw only the visible pages.** Every paint, the viewer scans the page list against the scroll window.
  Pages that are off screen lose their cached bitmaps straight away, for all layers. Page Y offsets are computed
  in one pass whenever zoom or rotation changes, so there is no layout work per frame.
- **Bitmaps are cached at the exact pixel size.** A page bitmap is kept until the requested size changes. A
  small pool of canvases is reused: a pooled canvas is used for a page only if it is big enough and not more
  than 4x too big, so canvases are not reallocated on every zoom step.
- **Stretch-paint during zoom and scroll storms.** While zoom is being animated, the viewer stretches the bitmaps
  it already has and marks them as temporary. Real re-rasterisation happens only once things settle.
- **Layers are separate.** The page raster is never redrawn because of annotation or form edits. Text markups
  and drawings are composited onto a second per-page canvas. Forms and annotations each have their own cached
  per-page canvas. Each layer has its own dirty flag.
- **Partial redraw by dirty rectangle.** When one annotation changes, they keep the union of its old and new
  bounds. Only that rectangle of the composite is repainted, clipped, and only objects whose bounds intersect it
  are redrawn. Thumbnails use the same dirty rectangle.
- **One cooperative scheduler with fixed priorities.** A timer driven by requestAnimationFrame and throttled to
  about 25 Hz handles work in this order:
  1. paint;
  2. links for pages that are visible and already painted;
  3. one thumbnail per tick, skipped on ticks that painted the viewer;
  4. text extraction for one page per tick, visible pages first.

  Many repaint requests in a row collapse into one scheduled paint. Callbacks run after the paint.
- **Text is extracted lazily, in the background.** The viewer only needs text for visible pages; it fills the
  rest over idle ticks. Once every page has text, the native text cache is freed. Search runs one page per
  `setTimeout` so the UI never blocks, and results stream in per page.
- **Thumbnails reuse work.** If the main page raster exists, the thumbnail is drawn from it. Otherwise a small
  raster is requested at thumbnail size. Thumbnails render one per tick at the lowest priority.
- **Painting waits for fonts.** Before painting, they collect the fonts that visible forms, free text and stamps
  need. If any are still loading, the paint is put back on the queue, so text is never drawn in a fallback font
  and then repainted.
- **Fast hit-testing.** A current-page detector is rebuilt per paint from the visible page rectangles only. The
  current page is the first fully visible page, or else the one with the most visible height.
- **Original appearances are drawn until an object is touched.** For annotations and fields that come from the
  file, they draw the PDF's own appearance stream (a bitmap from the engine). They only switch to their own
  renderer once the object is edited. This is fast, and it keeps the file's look exactly.

## 3. Data model shape (the concepts to mirror)

- **Document:** source bytes, the page list in display order, the field tree, the undo stack, a dirty flag, and
  a search state.
- **Page:** index in the source file (empty for an inserted blank page), size in PDF points from the crop box,
  intrinsic rotation plus user-applied rotation, annotations, widgets, per-layer dirty flags, and cached
  rasters keyed by pixel size. Deleting or reordering pages changes only this list. The source stays intact
  until save.
- **Annotation:** a stable ID, the source object reference if it came from the file, subtype, rect (PDF user
  space, bottom-left origin), colour, opacity, border width/style, author, created/modified dates, contents,
  replies (a thread), flags (hidden/print/locked), and a "modified" flag that decides whether to draw the
  original appearance or our own. Each subtype adds its geometry:
  - quads for text markup;
  - one or more point lists for ink;
  - end points and end styles for lines;
  - a vertex list for polygons and polylines;
  - rich text, font and alignment for free text;
  - an icon name for notes and stamps.
- **Field / widget split:** the field holds the fully-qualified name, type, value, default value, flags
  (read-only, required, multiline, comb, max length, password), options, and format/validate/calculate actions.
  A widget holds the page, rect, border and background colours, the default-appearance font and size, and for
  checkboxes and radios the name of its "on" state. One field can have many widgets on different pages.
  Changing the value updates every widget.
- **Undo:** one command per user action (add, delete, move/resize, property change, field value, page operation),
  each with do/undo. Group drag sequences into one entry. Use src/core's UndoManager.

## 4. Algorithms worth copying (in concept)

1. **Page geometry with prefix sums.** Turn page sizes into an array of cumulative Y offsets at the current zoom.
   Find the visible range with a binary search on scroll top and bottom. Recompute only when zoom, rotation or
   the page list changes. With mixed page sizes, centre each page horizontally inside the widest page.
2. **Render queue with priorities and cancellation.** Order: visible pages, then one or two pages ahead in the
   scroll direction, then thumbnails, then text indexing. Run one pdf.js render at a time, or two at most.
   Cancel a render that is in flight when its page leaves the window or the zoom changes.
3. **Raster budget.** Cap the total raster pixels (say 3 to 4 viewports' worth). Also cap the pixels of a single
   canvas, because browsers fail silently above roughly 16 to 32 megapixels. Above that cap, lower the device
   pixel ratio or render tiles. Free off-screen canvases by setting their size to zero, so Safari actually
   releases the memory.
4. **Stretch, then sharpen, on zoom.** CSS-scale the existing canvases right away. Re-rasterise only after zoom
   input has been idle for about 150 ms. Swap the new bitmap in when it is ready, so there is no blank flash.
5. **Layer separation and dirty rectangles.** Keep the raster, the annotation layer, the form layer and the
   interaction overlay apart. An edit invalidates only its own layer, and only within the union of its old and
   new bounds.
6. **Text-markup creation from a selection.** Map the text selection to per-line glyph runs. Emit one quad per
   line run, in page space, and work out the annotation rect from the quads. When drawing, merge overlapping
   quads, or draw the highlight in multiply blend once per annotation, so overlaps do not double-darken. A
   squiggly line is a zig-zag whose period is proportional to the line height.
7. **Selection model.** Store a selection as (page, line, glyph) for the start and the end. Snap mouse
   positions to the nearest glyph: nearest line by vertical distance, then nearest glyph by horizontal
   midpoint. Double-click selects a word and triple-click selects a line. In our case, pdf.js's text layer gives
   us native browser selection over transparent spans, which is cheaper to build. Map that back to quads using
   `Range.getClientRects()` and the page transform.
8. **Search.** Use a per-page normalised text string with a map from string offset to text item. Normalise by
   folding ligatures, optionally stripping diacritics, collapsing whitespace, and joining words hyphenated across
   a line break. Scan pages incrementally and report results as they arrive. Highlight hits for visible pages
   only, and show the context around each hit in a results list.
9. **Ink.** Sample pointer events, including coalesced events. Simplify the path with a distance threshold, and
   optionally smooth it into quadratic curves. Store points in page space so zoom does not change them.
10. **Diffing page operations on save.** Given the original page count and the final list of source indices,
    derive the minimal deletions, then the moves, then the inserts. With pdf-lib it is simpler to build the output
    page order directly: copy or remove pages and insert blanks.
11. **Detecting deleted annotations on save.** Compare the annotation references in the source file with those
    still in the model. Every missing reference is removed from the page's annotations array.
12. **Coalesced repaint.** Use one "repaint requested" flag per layer, served by a single requestAnimationFrame.
    Never paint synchronously inside input handlers.

## 5. Mapping onto our stack (pdf.js + pdf-lib)

- **Opening the file.** Use pdf.js with the worker enabled. Load page 1 first to show it within 1 s. Fetch the
  remaining page sizes with `getPage` in idle batches. Until a page's real size is known, assume it matches the
  previous page, as the pdf.js viewer does.
- **Page DOM.** The design doc wants a per-page DOM, not a single canvas. Each page gets a fixed-size placeholder
  div. The visible ones (we find them with an IntersectionObserver plus prefix sums) get a canvas, a text layer,
  an annotation layer and a form layer. Unlike ONLYOFFICE's single canvas, this lets the browser compositor
  handle scrolling for free.
- **Annotations.** Import them with `page.getAnnotations()`. Render the original appearances inside the pdf.js
  canvas render. Draw our own annotations, and any we modified, in an SVG or canvas overlay. To hide an
  original that has been edited or deleted, check whether pdf.js annotation storage can suppress a single
  annotation's appearance. If it cannot, re-render that page without annotation appearances and draw every
  annotation on that page ourselves.
- **Forms.** Use DOM inputs placed over the widget rects (accessible, and gives native IME and spellcheck).
  Keep values in our field model, and push them into pdf.js annotation storage only if we use its rendering.
  Never `eval` the JavaScript in the PDF. Implement the common Acrobat formats (number/percent/date/special)
  in TypeScript as declarative formatters.
- **Saving.** Load the bytes into pdf-lib **only at save time** (or in idle time after the first paint), because
  parsing a large file with pdf-lib is slow. Ideally do the save in a worker.
  - Write each annotation as a proper PDF annotation dictionary **with an appearance stream**, so Acrobat,
    Chrome and Preview all show it.
  - Fill forms through the pdf-lib form API and regenerate widget appearances.
  - Remove deleted annotations by reference.
  - Apply rotation and page operations.

---

## 6. User-facing feature list (from pdfeditor UI), by priority, mapped to our design doc

ONLYOFFICE's pdfeditor has these toolbar tabs: File, Home, Comment, Insert, Edit (edit page text and objects),
Redact, Forms, View. The left rail has Search, Comments, Page thumbnails and Navigation (outline). The status
bar has page "n of N" with previous/next buttons, zoom, fit to page and fit to width. For comparison, the
document editor's tabs are File, Home, Insert, Layout, References, Collaboration, Review, Protection, View and
Draw. The spreadsheet editor's are File, Home, Insert, Layout, Formula, Data, Collaboration, Protection, View
and Draw.

### Must (v1, from the design-doc Goals)
| Feature | Notes |
|---|---|
| Open and render quickly; continuous vertical scroll | Lazy render; budget: page 1 < 1 s on big.pdf |
| Password-protected open | Show a prompt on pdf.js's password callback. Show a wrong-password error. |
| Zoom: +/-, presets, fit width, fit page, Ctrl+wheel and pinch | Stretch then sharpen. Keep the point under the cursor fixed while zooming. |
| Page navigation: "n of N" input, prev/next, first/last, PageUp/Down, Home/End | Current page = first fully visible page, else the one with most visible area |
| Thumbnails panel | Virtualised, lazy, low priority. Click to jump. Highlight the current page. |
| Outline (bookmarks) panel | Tree from the pdf.js outline. Resolve named destinations. |
| Text selection and copy | pdf.js text layer on visible pages only |
| Find with highlights, next/prev, match count, case/whole word | Incremental per page. `find()` returns the count (OfficeEditor contract). |
| Rotate view or pages (90° CW/CCW) | Saved to /Rotate. Rotating means re-rasterising. |
| Print | Render pages at about 150 to 200 dpi into a print iframe in batches. Include annotations. |
| Text-markup annotations: highlight, underline, strikeout | Built from the selection; colour and opacity |
| Ink (freehand pen) | Colour, width, opacity |
| Sticky note (text annotation) with comment text | Icon on the page and a popup/sidebar thread |
| Free text (typewriter / text box) | Font size, colour; edit in place |
| Shapes: rectangle, ellipse, line, arrow | Stroke, fill, width; move, resize, delete |
| Select, move, resize and delete annotations; property bar | Hit-test in page space; handles in the overlay |
| Fill AcroForms: text, checkbox, radio, combo, list | Tab order, required highlight, "clear fields" |
| Undo/redo for all edits | Core UndoManager |
| Save with annotations and form values baked in | pdf-lib; appearance streams; dirty tracking |
| View-only mode | No tools; forms read-only, or fillable if the host allows it (decide this) |
| Hand/pan tool and select tool | Switch with Space or H |

### Should (next)
- Squiggly underline, caret, polygon/polyline, cloud borders, line end styles.
- Stamps (Approved / Draft / Confidential and custom images), image insertion.
- Comments panel: list all annotations with author and date, threaded replies, filter by type.
- Page management: delete, reorder by dragging thumbnails, insert a blank page, copy pages between documents
  (pdf-lib can do this).
- Form niceties: number/date/percent formatting, keystroke masks, max length and comb fields, calculated fields
  (simple sum/average/product/min/max), next/previous field navigation.
- Links: follow internal and external links, with a confirmation before opening an external one, as they do.
- Document properties dialog (title, author, producer, PDF version, page size).
- Dark page mode (invert the page colours) and page background options.
- "Flatten on save" option for forms and annotations.

### Later
- Redaction (mark the text or area, then apply). This needs content-stream editing, not just an annotation, so
  it is hard with pdf-lib. Removing hidden information or metadata is easier.
- Editing existing page text and objects. ONLYOFFICE converts the page into editable shapes. This is very
  large; skip it in v1.
- Form authoring (adding new fields), signature fields and digital signatures, recipient roles.
- Co-editing, macros/JS, OCR for scanned pages, attachments, multimedia.

---

## 7. PDF pitfalls they handle that we must handle too

- **Coordinate systems.** PDF user space has its origin at the bottom left with y pointing up. The crop box can
  have a non-zero origin. /Rotate (0/90/180/270) applies on top of that, and /UserUnit can scale. Always convert
  through the page's viewport transform. Store annotation geometry in **unrotated PDF space**, and apply view
  rotation only when displaying.
- **Highlight quad point order.** The spec says the corners go counter-clockwise, but Acrobat and most producers
  write top-left, top-right, bottom-left, bottom-right. Read both and write the de-facto order.
- **Annotation appearance streams.** A viewer is allowed to ignore our dictionary keys and draw only /AP. So
  every annotation we write needs an /AP /N form XObject, with the right /BBox and /Matrix for rotated pages.
  Opacity goes in /CA and in an ExtGState inside the AP; highlights need a Multiply blend mode in the AP.
  Without an AP, the annotation is invisible in Chrome and Preview.
- **Popups and replies.** Notes link to a /Popup annotation. Replies use /IRT and /RT. Keep these links on
  round-trip, and do not render popups as standalone annotations.
- **Annotation flags.** Respect the hidden, no-view, print and read-only flags. Print only annotations that have
  the print flag set; set it on the annotations we create.
- **Field tree.** Names are hierarchical (parent.child), and values and flags are inherited from parent fields.
  A field can be merged with its widget into one dictionary, or have separate /Kids. One field can have widgets
  on several pages.
- **Checkbox and radio state names.** The "on" state is whatever name appears in /AP /N besides /Off. It is not
  always "Yes". Radio groups may share an on-state name across widgets ("radios in unison"). Export values can
  live in /Opt.
- **NeedAppearances, DA strings and fonts.** Some forms set NeedAppearances and have no APs at all. The default
  appearance string (font, size, colour) can say auto-size (size 0). pdf-lib's standard fonts are WinAnsi only:
  filling non-Latin text needs an embedded Unicode font, or the save throws or prints garbled glyphs. Plan to
  embed a subset font, or keep the field's own font when every glyph is in it.
- **Combo boxes.** /Opt can hold pairs of export value and display value. Editable combo boxes allow free text.
  Multi-select lists keep their selection in /I.
- **XFA forms.** Some forms are XFA only, or hybrid XFA plus AcroForm. Show them read-only with a notice. Drop
  the XFA on save only if we fill the AcroForm part; otherwise the XFA data is stale.
- **Encrypted PDFs.** pdf.js opens them with the password. pdf-lib cannot write encrypted files: loading with
  `ignoreEncryption` produces a corrupt output. Either refuse to save, or save an unencrypted copy and warn.
  Owner-password restrictions (no print / no modify) should be respected in the UI.
- **Digital signatures.** pdf-lib rewrites the whole file instead of appending an incremental update, so any
  existing signature becomes invalid. Detect signed documents and warn before saving.
- **Object/xref streams and broken files.** pdf.js tolerates broken xref tables, but pdf-lib is stricter. If
  pdf-lib fails to parse, keep viewing working and show an error only for save.
- **Outline destinations.** Named destinations, explicit [page /XYZ left top zoom] destinations, and /FitH and
  /FitR all need resolving. Page references must become page indices.
- **Page labels.** Roman-numeral front matter: show the label and the physical page number.
- **Mixed page sizes and rotations** in one document: geometry, thumbnails and fit-to-width must handle them per
  page.
- **Text extraction quirks.** These include ligatures (ﬁ, ﬂ), right-to-left and vertical text, invisible OCR text
  layers, Type3 fonts, missing ToUnicode maps (garbage text, nothing to fix), and duplicate overprinted text
  (deduplicate items at the same position).
- **CMaps and standard fonts.** pdf.js needs `cMapUrl` and `standardFontDataUrl` pointed at bundled assets,
  otherwise CJK and non-embedded fonts render wrongly. The app has to serve these assets.
- **Canvas limits.** Large pages at high zoom times device pixel ratio go past browser canvas limits (iOS is the
  strictest). Clamp the size or tile.
- **Memory with 300+ pages.** Never keep every page's canvas, text layer or `PDFPageProxy` alive. Call
  `page.cleanup()` on pages that leave the window.

---

## 8. Recommended src/pdf breakdown

Each file stays under about 600 lines. Pure-logic files have no DOM and get colocated vitest tests.

| File | Responsibility |
|---|---|
| `index.ts` | Exports `createPdfEditor`; injects CSS once per document |
| `editor.ts` | Implements OfficeEditor: wires the loader, viewer, tools, toolbar, undo, dirty flag, events |
| `loader.ts` | pdf.js setup: worker, cMap and standard-font URLs, password prompt, loading progress |
| `geometry.ts` | Page sizes to prefix-sum offsets, visible range by binary search, zoom/fit, rotation (pure) |
| `coords.ts` | PDF user space ↔ page CSS pixels ↔ client, for each rotation (pure) |
| `scheduler.ts` | Priority render queue (visible, prefetch, thumbnails, text), cancellation, idle work |
| `raster-cache.ts` | Canvas pool, pixel budget, LRU release, max canvas size and DPR clamping |
| `page-view.ts` | Per-page placeholder, layer stack lifecycle, stretch-then-sharpen on zoom |
| `viewer.ts` | Scroll container, IntersectionObserver, current-page detection, navigation, pan tool |
| `text-layer.ts` | pdf.js text layer for visible pages; selection to quads per line |
| `text-index.ts` | Lazy per-page normalised text plus offset map, background indexing (pure core) |
| `search.ts` | Incremental find, hit list, highlight overlay, next/prev |
| `thumbnails.ts` | Virtualised thumbnail rail, low-priority renders, click to navigate, later drag to reorder |
| `outline.ts` | Outline tree panel and destination resolution |
| `model.ts` | Types for pages, annotations, fields and widgets; the page-order list (pure) |
| `annot-import.ts` | pdf.js annotation data → model: quads, ink, popups, replies, flags (pure) |
| `annot-render.ts` | Draws model annotations into the overlay (SVG or canvas), with dirty-rect repaint |
| `annot-tools.ts` | Tool state machine: markup from selection, ink capture and simplification, shapes, note, free text |
| `annot-edit.ts` | Selecting, handles, move/resize/delete, property changes as undoable commands |
| `forms.ts` | Field tree, DOM widgets per visible page, value sync, tab order, required/read-only |
| `form-format.ts` | Number/percent/date/special formatting and keystroke rules, no eval (pure) |
| `appearance.ts` | Builds AP stream content for each annotation type and for form widgets (pure strings/ops) |
| `save.ts` | pdf-lib pipeline: page order and rotation, delete/replace/add annotations, fill fields, flatten option |
| `print.ts` | Batch-renders pages at print DPI with annotations into a print frame |
| `toolbar.ts` / `sidebar.ts` | Toolbar groups and left panel tabs (thumbnails / outline / comments / search) |
| `pdf.css` | `snx-pdf-*` classes using the theme variables |

**Toolbar layout** (one row, condensed from their tabs): file group [Save, Print, Download] · [Undo, Redo] ·
[Select, Hand] · zoom group [−, %, +, Fit width, Fit page] · [Rotate CCW, Rotate CW] · annotate group
[Highlight, Underline, Strikeout, Note, Free text, Pen, Rectangle, Ellipse, Line/Arrow] · style [colour,
opacity, width] · [Find]. Left rail toggles: Thumbnails, Outline, Comments. Status bar: page n/N input,
prev/next, zoom. Every control gets a `data-testid` (for example `pdf-tool-highlight`, `pdf-zoom-in`,
`pdf-page-input`, `pdf-thumb-<n>`, `pdf-page-<n>`).

**Perf test hooks to plan for:**
- time to first page canvas on big.pdf;
- the number of live canvases after scrolling through 300 pages (must stay bounded);
- frame time while scrolling;
- search over 300 pages must not block the main thread for more than 50 ms per chunk.
