# snx-office

Shipthis's own DOCX, XLSX and PDF viewer/editor, written in framework-agnostic TypeScript and shipped as
one web component (`<snx-office>`) plus a small JS API. Files never leave the browser.

- **No server.** Opening, editing, saving and exporting all run in the page.
- **Fast on big files.** A 100k-row sheet, a 300-page PDF and long Word documents open in well under a second; see [Performance](#performance).
- **Permissive dependencies only:** `fflate` (MIT), `pdfjs-dist` (Apache-2.0), `pdf-lib` (MIT). No ONLYOFFICE code, see [Licensing](#licensing).

## Features

### XLSX (spreadsheet)
- **Grid:** canvas grid that draws only the visible cells (DPR-aware, 60 fps scrolling on 1M cells), frozen panes, merges, hidden rows/cols, drag-resize and autofit, zoom.
- **Formatting:** fonts, fills, all border styles, alignment/wrap/rotation/indent, number formats (dates, currency, percent, custom), Excel-like General rounding and `####`.
- **Editing:**
  - In-cell editor and formula bar with reference colouring, click/arrow point mode, F2/F4, function autocomplete and signature hints.
  - Typed-input parsing (numbers, %, currency, dates, booleans, `'` text).
  - Fill handle (series detection), copy/cut/paste (internal with formulas; TSV/HTML from Excel and Google Sheets, including Sheets number formats and formulas). Cut-and-paste moves the references that point into the cut block.
  - Insert/delete rows/cols rewrites references, defined names, comments, picture/chart anchors and chart series.
  - Clicking another sheet tab while typing a formula inserts a `Sheet!A1` reference.
  - Sort, AutoFilter, find & replace, formatting toolbar, format painter, hyperlinks, undo/redo for everything.
- **Sheets:** add, rename, delete (asks first when the sheet has content), duplicate, move, hide/unhide, tab colours.
- **Formulas:** own engine with an incremental dependency graph, 300+ functions (math, stats, logical, lookup incl. XLOOKUP, text, date, financial, info), cross-sheet and named ranges, circular references evaluate to 0 and are reported (as in Excel), 1900 and 1904 date systems. Shared-range aggregates (SUM/AVERAGE/COUNT/MIN/MAX) are cached per calculation pass; cached values from the file are reused on open.
- **Display:** rich-text cells (editing keeps the runs), row auto-fit for wrap and font changes, Center Across Selection, conditional formatting (cellIs, expression, colour scales, data bars, icon sets, top/bottom, average, duplicates, text, dates), pictures and charts as read-only overlays, comments (add/edit/delete), list data-validation drop-downs, status bar Sum/Average/Count.
- **Output:** save XLSX (untouched parts copied byte-for-byte), export CSV (toolbar button, UTF-8 with BOM)/HTML, print.

### DOCX (word processor)
- **Layout:** paginated layout with sections, page size/margins/orientation, headers/footers (first/even), page numbers.
  - Paragraphs: alignment, indents, spacing, keep/widow rules, tabs with leaders.
  - Runs: bold, italic, underline styles, strike, sub/superscript, fonts, colour, highlight.
  - Styles with `basedOn` inheritance and theme fonts/colours; numbered and bulleted lists; tables (merges, borders, shading, header rows repeated, rows split across pages); inline images; floating images with square/tight/through/top-and-bottom wrapping; right-to-left (bidi) paragraphs; hyperlinks; fields; footnotes; table of contents (cached result).
- **Editing:**
  - Caret and selection (mouse, keyboard, double/triple click), typing, IME, Backspace/Delete, Enter.
  - Formatting toolbar with style picker, lists, indent.
  - Tables: insert, rows/cols, merge/split, column resize.
  - Images, links, page breaks, clipboard (plain/HTML/internal), find & replace, format painter, undo/redo.
  - Ruler with draggable indents, page setup dialog, header/footer editing, navigation pane, word count.
- **Review:** comments shown as balloons (read-only), tracked changes shown with accept-all / reject-all. A host can write a tracked replacement or insertion at a quoted passage: `(editor as DocxEditor).suggest({ quote, text, mode, paragraph, author })`, select one with `showQuote(quote, paragraph)`, and highlight passages without writing to the file: `editor.review.setMarks([{ id, quote, paragraph, color }])`, then `editor.review.showMark(id)` draws one stronger and scrolls to it, and `editor.review.onMarkClick = (id) => …` hears a click in one. With `track` on, every edit of the text is a tracked change by `author`, and changes by others are drawn in purple. Enter starts a new line inside the paragraph and a paste is its plain text; joining paragraphs, formatting, tables, pictures and links are refused (`snx-refused`).
- **Output:** save DOCX (unknown XML preserved, untouched parts byte-identical), export PDF (offline, via pdf-lib, with real selectable text and vector borders), HTML and TXT, print (mixed portrait/landscape sections keep their paper size).

### PDF
- **Viewing:** pdf.js rendering in two workers (parsing and rasterising off the main thread), lazy pages with released canvases, text selection, incremental search with highlights, thumbnails, outline, links, zoom/fit/rotate, two-page view, document properties, password-protected files (RC4 40–128, AES-128, AES-256; user or owner password), print.
- **Annotations:** highlight, underline, strikeout, ink, rectangle, ellipse, line, arrow, free text, sticky note, stamps, signature; move/resize/recolour, comments panel.
- **Forms:** fill AcroForm fields (text, checkbox, radio, dropdown, list).
- **Pages:** insert blank, delete, rotate, reorder by dragging thumbnails or from the keyboard (Alt+arrows), merge another PDF (its form fields stay fillable), extract. Deleting pages also removes bookmarks and links that pointed at them.
- **Saving:** done in a worker with pdf-lib; annotations become real PDF annotations with appearance streams. Ordinary edits are saved incrementally (only changed objects are appended), so signed files keep their original signed bytes. Encrypted files are saved encrypted with the same passwords. Flattened export. Save failures are shown on screen and emitted as `snx-error`.

### All formats
- **View-only mode** (`mode="view"`): the editing UI is hidden and changes are refused.
- **Undo/redo**, dirty tracking, `change`/`save`/`error` events.
- **Every interactive element** has a `data-testid`.

## Usage

```bash
npm install @shipthisco/snx-office
```

The package is on GitHub Packages, so point the `@shipthisco` scope at it in `.npmrc` first. GitHub asks for a
token with `read:packages` even for public packages:

```
@shipthisco:registry=https://npm.pkg.github.com
//npm.pkg.github.com/:_authToken=${GITHUB_TOKEN}
```

### Web component

```html
<snx-office src="/files/invoice.docx" mode="edit" style="display:block;height:80vh"></snx-office>
<script type="module">
  import { defineSnxOffice } from '@shipthisco/snx-office';
  defineSnxOffice(); // registers <snx-office>
</script>
```

| Attribute / property | Meaning |
|---|---|
| `src` | URL to fetch and open. |
| `.data = ArrayBuffer \| Uint8Array` | Open bytes you already have (preferred for signed URLs). |
| `file-name` | Used for type detection fallback and downloads. |
| `kind` | Force `docx` / `xlsx` / `pdf` (normally detected from the bytes). |
| `mode` | `edit` (default) or `view`; can be changed at any time. |
| `.t` | Translation function, see [i18n](#i18n). Set it before `.data`/`src`. |
| `.author` | Name used for comments and annotations. |
| `.track` | Word files: every edit is a tracked change by `.author`; one that cannot be tracked is refused. Set it before `.data`. |
| `.hideToolbar` | The host has its own toolbar: the built-in one is left out. In a Word file the ruler and the status bar go too, and Ctrl+S, Ctrl+plus and Ctrl+minus are left to the host. Set it before `.data`. |
| `.editor` | The live `OfficeEditor` (see below), or `null`. |
| `.save()` | `Promise<Uint8Array \| null>` in the native format. |

Events (DOM `CustomEvent`s on the element):

| Event | `detail` |
|---|---|
| `snx-ready` | `{ kind }` — first screen painted |
| `snx-change` | `{ dirty }`; in Word files `false` again once an undo comes back to the text opened or last saved |
| `snx-save` | `{ bytes, mime, fileName }` |
| `snx-error` | `{ message, cause? }` |
| `snx-page` | `{ page, pages }`, Word files: the page in view (1-based) and the number of pages, on opening and when one of them changes |
| `snx-refused` | `{}`, Word files with `.track`: an edit was not made, because it could not be tracked |

Give the element a height (it fills it; the editors scroll internally).

### JS API

```ts
import { openDocument, MIME, type OfficeEditor } from '@shipthisco/snx-office';

const editor: OfficeEditor = await openDocument(containerEl, bytes, { fileName: 'report.xlsx', mode: 'edit', t, author: 'Ana' });
editor.on('change', ({ dirty }) => …);
const out = await editor.save();               // Uint8Array
await editor.export?.('csv');                  // xlsx: csv|html|xlsx · docx: pdf|html|txt|docx|print · pdf: pdf|pdf-flat
editor.setMode('view'); editor.undo(); editor.redo(); editor.print();
editor.setZoom(1.5); editor.find('MSKU'); editor.destroy();
```

`OfficeEditor` is defined in `src/core/types.ts`. Each format is a separate lazily loaded chunk, so opening a
PDF never downloads the spreadsheet code and vice versa.

### Theming

All UI uses CSS custom properties set on `.snx-office`. Override them on the element or an ancestor:

```css
snx-office {
  --snx-bg: #f3f4f6; --snx-surface: #fff; --snx-border: #d1d5db; --snx-text: #111827; --snx-muted: #6b7280;
  --snx-accent: #2563eb; --snx-accent-soft: #dbeafe; --snx-selection: rgba(37,99,235,.18);
  --snx-font: system-ui, sans-serif;
}
```

Module CSS is injected once per document as `<style data-snx-office="…">`; class names are prefixed
`snx-<kind>-`.

### i18n

Every user-facing string is passed through `t(englishSentence)`. Plug in your translator:

```ts
el.t = (s) => translations[lang][s] ?? s;   // before setting .data / src
```

No translation catalogue ships with the library; collect the keys by wrapping `t` and logging misses.

## Serving the runtime assets (pdf.js worker etc.)

The PDF editor needs files that are fetched at runtime, not bundled into JS. They are all in `dist/assets/`:
- `pdf.worker.min-*.mjs`: the pdf.js parser worker.
- `pdf.renderer.min-*.mjs`: the off-main-thread renderer.
- `pdf-save-worker.js`: the pdf-lib save worker.
- CMaps (`*.bcmap`), standard fonts (`*.pfb`, `*.ttf`) and wasm image decoders.

Nothing is fetched from a CDN.

By default the library resolves them **relative to its own module URL** (`new URL('../assets/…', import.meta.url)`),
so serving `dist/` as-is works with no setup. If your bundler moves the JS (Angular, webpack, Vite's
dependency pre-bundling), copy `dist/assets/` to a public folder and tell the library where it is,
**before the first PDF is opened**:

```ts
import { setAssetBaseUrl } from '@shipthisco/snx-office';
setAssetBaseUrl('/assets/snx-office/');   // must end up serving dist/assets/* at this path
```

Notes for hosts:
- `.mjs` must be served as `text/javascript` (Angular's dev server and nginx defaults do).
- A strict CSP needs `worker-src 'self' blob:` and `script-src 'self'`; `wasm-unsafe-eval` is needed for the wasm image decoders (JBIG2/JPEG2000 scans).
- If the save worker cannot start, saving falls back to the main thread automatically.

## Embedding in shipthis-nx (Angular)

1. **Serve the assets.** In `angular.json`, under `architect.build.options.assets`:
   ```json
   { "glob": "**/*", "input": "node_modules/@shipthisco/snx-office/dist/assets", "output": "assets/snx-office" }
   ```
2. **Write a wrapper component.** Register the element once, use `CUSTOM_ELEMENTS_SCHEMA`, and pass the bytes of the signed URL:

```ts
// snx-office-viewer.component.ts
import { Component, CUSTOM_ELEMENTS_SCHEMA, ElementRef, EventEmitter, Input, OnChanges, Output, SimpleChanges, ViewChild, inject } from '@angular/core';
import { HttpClient } from '@angular/common/http';
import { firstValueFrom } from 'rxjs';
import { defineSnxOffice, setAssetBaseUrl, type SnxOfficeElement } from '@shipthisco/snx-office';

setAssetBaseUrl('/assets/snx-office/');
defineSnxOffice();

@Component({
  selector: 'app-snx-office-viewer',
  standalone: true,
  schemas: [CUSTOM_ELEMENTS_SCHEMA],
  template: `<snx-office #el [attr.mode]="mode" [attr.file-name]="fileName"
               (snx-change)="dirty.emit($any($event).detail.dirty)"
               (snx-error)="error.emit($any($event).detail.message)"
               style="display:block;height:100%"></snx-office>`,
})
export class SnxOfficeViewerComponent implements OnChanges {
  @Input({ required: true }) signedUrl!: string;
  @Input() fileName = '';
  @Input() mode: 'view' | 'edit' = 'view';
  @Output() dirty = new EventEmitter<boolean>();
  @Output() error = new EventEmitter<string>();
  @ViewChild('el', { static: true }) el!: ElementRef<SnxOfficeElement>;
  private http = inject(HttpClient);

  async ngOnChanges(ch: SimpleChanges): Promise<void> {
    if (!ch['signedUrl'] || !this.signedUrl) return;
    const host = this.el.nativeElement;
    host.t = (s) => s;                    // plug in the app's translate service here
    // Signed S3/GCS URLs: fetch the bytes yourself (no auth headers are added by the library).
    host.data = await firstValueFrom(this.http.get(this.signedUrl, { responseType: 'arraybuffer' }));
  }

  /** Bytes to upload back (PUT to a signed upload URL, etc.). */
  save(): Promise<Uint8Array | null> { return this.el.nativeElement.save(); }
}
```

3. **Change mode at runtime** by binding `mode`; the element applies it without reloading.

Run the component outside `NgZone` if you see change-detection churn: the editors use `requestAnimationFrame` heavily.

## Architecture

```
src/core     contract (OfficeEditor), Emitter, UndoManager, OpcPackage (zip via fflate), XML helpers, Toolbar, theme.css, asset base
src/shell    <snx-office>, detectKind (magic bytes), openDocument() with one lazy chunk per kind
src/formula  tokenizer → parser → AST evaluator, dependency graph with incremental recalc, 300+ functions (pure, no DOM)
src/xlsx     model (packed typed-array cell store), io (hand-written sheet XML scanner, writer), view (canvas grid),
             edit (cell editor, commands, clipboard, sort/filter), cf (conditional formats), drawing, notes
src/docx     model (immutable props, ops with inverses), io (offset-preserving XML scanner, writer),
             layout (incremental, time-sliced pagination), render (virtualized DOM pages), editor
src/pdf      pdf.js viewer, annots, forms, page ops, save (pdf-lib in a worker)
```

How each format stays fast:
- **XLSX:**
  - Cells live in packed typed arrays, with no object per cell. Sheets are parsed lazily by a string scanner (no DOMParser).
  - The canvas redraws only the newly exposed strip when scrolling.
  - Recalculation follows the dependency graph, which builds after the first paint.
  - Unchanged parts are copied verbatim on save.
- **DOCX:**
  - Layout restarts at the edited paragraph and reuses the old pages once it converges.
  - Pages outside the viewport are placeholders; line DOM is reused.
  - Measurements are cached per font and word.
  - Expensive derived data (word count, comment positions) runs off the keystroke path.
- **PDF:**
  - Parsing and rasterising run in workers.
  - Only the visible ±1–2 pages are rendered; off-screen canvases are freed, under a 36 MP pixel budget.
  - Search runs in ≤8 ms slices.
  - Annotations are lightweight SVG overlays per visible page; saving runs in a worker.

**Round-trip rule.** Readers keep the original package. Writers replace only the parts they own and re-emit
the XML they did not model.

## Performance

Measured in headless Chromium with Playwright (`tests/e2e/perf.spec.ts`) on an Apple-silicon Mac at 1400×850 and DPR 1.
Times include fetching the fixture from the dev server.

| Scenario | Budget | Measured |
|---|---|---|
| `big.xlsx` (100k rows × 10 cols, 1M cells, 10k formulas): select → first frame | < 3 s | 530–735 ms (658 ms in the last full run) |
| `big.xlsx` scroll, 60 px/frame × 300 frames: frame interval | 60 fps | median 16.7, p95 16.8 ms |
| `big.pdf` (300 pages): select → first page canvas | < 1 s | 193–199 ms |
| `big.pdf` scroll, 80 px/frame × 300 frames | 60 fps | p95 16.8 ms, ≤ 5 live canvases |
| `invoice.docx`: select → first page | < 1 s | 57 ms |
| DOCX typing on invoice.docx: keydown → model + layout + DOM + forced style/layout | < 16 ms | median 0.9, p95 1.1 ms |
| XLSX in-cell typing on big.xlsx: keydown → handled + forced style/layout | < 16 ms | median 0.4, p95 0.5 ms |
| XLSX commit of a cell on big.xlsx: keydown → next frame | — | 1.5–16.5 ms (upper end seen with Playwright running tests in parallel) |
| XLSX 20k rows of %-of-total + running sums (`tests/e2e/xlsx-qa.spec.ts`): open + calc / one edit | — | 413–587 ms / 57–61 ms |
| DOCX typing in a 4000-row table (`tests/e2e/docx-qa.spec.ts`) | < 16 ms | median 4.6, p95 8.2 ms |
| DOCX export of an 8-page document to PDF (vector text) | — | 3.6 kB file |

From the module test suites (unit tests and Chromium runs by the module authors):

| Scenario | Measured |
|---|---|
| XLSX: read big.xlsx (43 MB of sheet XML) | ~400 ms |
| XLSX: insert a row on big.xlsx | 43 ms |
| XLSX: sort 100k rows | ~250 ms |
| XLSX: find over 1M cells | 84 ms |
| XLSX: save | ~1 s |
| Formula engine: rebuild 100k formulas | ~250 ms |
| Formula engine: full rebuild of heavy.xlsx (400k formulas, node) | 1.8 s (was 242 s) |
| XLSX formula-heavy files in Chromium, open / commit an edit: 10k-row abs-sum, 100k-row abs-sum, 100k-row cumulative, heavy.xlsx (400k formulas) | 286 / 33 ms, 353 / 120 ms, 347 / 112 ms, 0.84 s / 192 ms |
| XLSX heavy2 (300k formulas): formula engine memory (node); open + calc + edit + save in Chromium after GC | 155 MB (was 431 MB); 110 MB |
| Formula engine: edit one cell under 100k formulas | ~6 ms |
| DOCX: 315-page document, ready (first page) | 74 ms |
| DOCX: 315-page document, all pages laid out | 168 ms |
| DOCX: typing at page 150 | ~1 ms |
| DOCX: typing in a 3000-row table / Enter in a cell / insert row (unit test) | 0.45 / 2.6 / 2 ms (were 28 / 31 / 34 ms) |
| DOCX: typing in a 30,000-word paragraph (Chromium, median) | 3.7 ms (was 15.2 ms) |
| PDF: add one annotation to big.pdf and save (incremental) / delete a page and save (full rewrite) | ~22 ms, +2.1 kB / ~45 ms |
| PDF: save of 6,000 annotations, run in a worker | 1.8 s, no long tasks |

## Bundle

`npm run build` produces an ES module library. Each format is its own chunk, loaded on first use.
Sizes come from Vite's build output, gzip in parentheses.

**JS chunks:**

| File | Size (gzip) |
|---|---|
| `dist/snx-office.js` (entry: element, detection, theme) | 6 kB (2.4 kB) |
| `dist/chunks/xlsx-*.js` | 561 kB (162 kB) |
| `dist/chunks/docx-*.js` | 347 kB (101 kB) |
| `dist/chunks/pdf-*.js` (pdf.js main + editor) | 743 kB (197 kB) |
| `dist/chunks/es-*.js` (pdf-lib, loaded only for DOCX → PDF export or the main-thread save fallback) | 503 kB (184 kB) |

**Assets in `dist/assets/`:**

| File | Size (gzip) |
|---|---|
| `pdf.worker.min-*.mjs` | 1.27 MB (380 kB) |
| `pdf.renderer.min-*.mjs` | 122 kB (36 kB) |
| `pdf-save-worker.js` | 458 kB (189 kB) |
| CMaps, fonts and wasm | ≈5 MB in ~190 files, fetched only when a PDF needs them |

`dist/types/` holds the `.d.ts` files (`types` in package.json).

## Development

```bash
npm run dev          # demo at http://localhost:5310 (fixture picker, mode switch, download)
npm test             # vitest unit tests (jsdom)
npm run typecheck
npm run build        # dist/ (library + types)
npx playwright test  # e2e + perf against the demo (starts or reuses the dev server on 5310)
```

Fixtures in `fixtures/` are generated by `scripts/` (python-docx, openpyxl, pdf-lib).

## Known gaps

An honest list of what is still missing or approximate, as of the last QA round.

- **XLSX:**
  - Merges: deleting columns while a merged cell is selected removes all of the merge's columns, because the selection expands to the whole merge (we believe Excel does the same).
  - Center Across Selection: text only spans following cells that also have that alignment; a single cell with it is clipped at its own edge.
  - `#SPILL!`/`#CALC!` results are saved as error values; dynamic-array spilling is not implemented.
  - Pasting dates from Google Sheets into a 1904-date workbook does not apply the 1904 offset.
  - Undo snapshots for large structural edits are not memory-optimised.
  - No threaded comments; typed input isn't validated against data validation.
  - Charts and pictures are read-only overlays (they move with inserted/deleted cells but cannot be edited).
- **DOCX:**
  - Floating images: inside table cells they render inline; wrapping applies only on the anchor page and not in RTL paragraphs; "tight" wraps as a rectangle; floats cannot be selected or dragged.
  - RTL: simplified word-level bidi resolved per line; no direction overrides/isolates; tab stops in RTL lines are approximate; Arabic joining breaks where formatting changes mid-word. Bidi paragraphs swap left/right alignment and indents, as Word does.
  - PDF export uses the PDF base fonts (Calibri becomes Helvetica, etc.); text those fonts cannot encode (CJK, Arabic, emoji) is drawn as a small image per fragment and is not searchable; no link annotations or bookmarks.
  - Enter or row insertion in a long table shifts later page breaks; the rest re-paginates in the background (visible pages stay synchronous).
  - Enter at the start of a 30,000-word paragraph takes about 10 ms; line breaking scans the whole paragraph (~1.5 ms).
  - Triple-click does not include the paragraph mark, so triple-click + font size does not resize the list number (Word does).
  - Multi-column sections are laid out as one column.
  - Comments are read-only; tracked changes can only be accepted or rejected all at once.
- **PDF:**
  - Non-Latin text in free text and form fields is saved as an image in the appearance (pdf-lib needs fontkit to embed fonts, which is not a dependency); it stays searchable through the comment text / field value but is not selectable on the page.
  - Only standard password security; no certificate encryption. AES-256 passwords are not SASLprep-normalised.
  - Signed files: DocMDP restrictions are not checked; edits are appended and the user is warned. Flattening/extracting a signed file produces an unsigned copy.
  - Flattening ignores field rotation (`/MK /R`).
  - On screen, annotations under HTML form fields are hidden by the field input (they are visible in the saved file).
  - The PDF's own JavaScript is not run (e.g. form calculations).
- **General:**
  - Fidelity is checked against python-docx, openpyxl, pdf.js and pdf-lib, not yet against Word or Excel themselves.
  - Calibri/Cambria are approximated by metric-scaled fallbacks unless the host provides Carlito/Caladea.
  - Only Chromium is covered by automated tests.
  - Five source files exceed the ~600-line guideline: `src/formula/numfmt.ts` (850), `src/xlsx/view/sheetView.ts` (677), `src/xlsx/view/paint.ts` (644), `src/formula/functions/lookup.ts` (632), `src/pdf/viewer.ts` (610).

## Licensing

snx-office is Shipthis proprietary code, see [LICENSE](LICENSE). It was written from scratch. The ONLYOFFICE sources (AGPL-3.0) were
read only to understand architectural approaches. **No ONLYOFFICE code was copied or paraphrased.**

Runtime dependencies, all permissive:

| Package | Licence |
|---|---|
| fflate | MIT |
| pdfjs-dist | Apache-2.0 |
| pdf-lib | MIT |

The build also copies pdf.js runtime data files into `dist/assets`. Their licence texts are emitted to
`dist/licenses/` and must ship with the library:

| Files | Licence |
|---|---|
| pdf.js workers, CMaps | Apache-2.0 |
| Foxit standard fonts (`*.pfb`) | BSD-3-Clause (PDFium) |
| OpenJPEG, JBIG2 (PDFium), qcms and QuickJS wasm | BSD/MIT |
| **`LiberationSans-*.ttf`** | **GPL-2.0 with a font exception** (Red Hat Liberation 1.x) |

The Liberation fonts are separate data files that pdf.js fetches to draw PDFs which use, but do not embed,
Helvetica/Arial. They are not linked into our code; this is ordinary aggregation. If legal prefers to avoid
shipping any GPL file, delete `LiberationSans-*.ttf` from the served assets. pdf.js should then fall back to
system fonts for those PDFs (not yet tested).
