/**
 * Build the saved PDF with pdf-lib (pure: bytes + plain model in, bytes out; runs in a worker).
 *  1. load the original, decrypting it when it is encrypted (the key is kept to re-encrypt),
 *  2. fill changed form fields and regenerate only their appearances,
 *  3. apply the page list (order, deletions, blank pages, merged pages, rotation) and prune
 *     bookmarks / destinations / links that pointed at removed pages,
 *  4. drop originals the user deleted or edited, then write our annotations as real annotation
 *     dictionaries with appearance streams (or burn them into the page when flattening),
 *  5. write: an incremental update (original bytes untouched, only changed objects appended) when
 *     the page structure is unchanged or the file is signed; otherwise a full, garbage-collected
 *     rewrite. Encrypted files are written encrypted with their own key.
 */
import { PDFArray, PDFDict, PDFName, PDFRef, StandardFonts, degrees, type PDFDocument, type PDFPage } from 'pdf-lib';
import type { Annot } from '../annots/model';
import type { FieldChange } from '../forms/store';
import type { PageEntry } from '../pages';
import { annotDict, appearanceStream, burnIn, removeAnnots, type AnnotFonts } from './annots-out';
import { adoptFields, fillFields, flattenForms } from './forms-out';
import { loadPdf } from './load';
import { pruneDestinations } from './prune';
import { platformRasterizer, type TextRasterizer } from './unicode';
import { appendIncremental, changedRefs, collectGarbage, lastXref, snapshot, writeFull, type Crypto } from './writer';

export interface SaveInput {
  original: Uint8Array;
  /** Password the original was opened with (encrypted files). */
  password?: string;
  /** Merged documents by source id (> 0). */
  sources: { id: number; bytes: Uint8Array; password?: string }[];
  /** Page list; null keeps the original pages untouched. */
  pages: PageEntry[] | null;
  /** Annotations to write (page = entry key; for pages === null the key is the original page index). */
  annots: Annot[];
  /** Original annotations to remove: pdf.js id ("12R") and page key. */
  removed: { sourceId: string; page: number }[];
  fields: FieldChange[];
  /** Burn annotations and form fields into the page content (always a full rewrite). */
  flatten?: boolean;
  /** Write a new, standalone file even when an incremental update would do (extracted pages, print copies). */
  rewrite?: boolean;
}

export interface SaveResult {
  bytes: Uint8Array;
  warnings: string[];
  /** How the file was written. */
  mode: 'incremental' | 'full';
  /** The original carried digital signatures. */
  signed: boolean;
}

export interface SaveDeps {
  /** Draws text the standard fonts cannot encode; defaults to the platform canvas. */
  raster?: TextRasterizer | null;
}

export function parseSourceId(id: string): PDFRef | null {
  const m = /^(\d+)R(\d*)$/.exec(id);
  return m ? PDFRef.of(Number(m[1]), m[2] ? Number(m[2]) : 0) : null;
}

const norm = (r: number) => (((Math.round(r / 90) * 90) % 360) + 360) % 360;

/** True when any signature field of the AcroForm carries a signature value. */
export function isSigned(doc: PDFDocument): boolean {
  const acro = doc.catalog.lookupMaybe(PDFName.of('AcroForm'), PDFDict);
  const fields = acro?.lookupMaybe(PDFName.of('Fields'), PDFArray);
  if (!fields) return false;
  const ctx = doc.context;
  const stack: { d: PDFDict; ft?: string; depth: number }[] = [];
  for (const r of fields.asArray()) {
    const d = r instanceof PDFRef ? ctx.lookupMaybe(r, PDFDict) : undefined;
    if (d) stack.push({ d, depth: 0 });
  }
  while (stack.length) {
    const { d, ft: inherited, depth } = stack.pop()!;
    const ft = d.get(PDFName.of('FT'))?.toString() ?? inherited;
    if (ft === '/Sig' && d.get(PDFName.of('V'))) return true;
    const kids = d.lookupMaybe(PDFName.of('Kids'), PDFArray);
    if (kids && depth < 32)
      for (const k of kids.asArray()) {
        const kd = k instanceof PDFRef ? ctx.lookupMaybe(k, PDFDict) : undefined;
        if (kd) stack.push({ d: kd, ft, depth: depth + 1 });
      }
  }
  return false;
}

/** Same pages, same order, at most rotated: the page tree itself need not change. */
function sameOrder(pages: PageEntry[], count: number): boolean {
  return pages.length === count && pages.every((e, i) => e.src === 0 && !e.blank && e.index === i);
}

export async function buildPdf(input: SaveInput, deps: SaveDeps = {}): Promise<SaveResult> {
  const warnings: string[] = [];
  const raster = deps.raster === undefined ? platformRasterizer() : deps.raster;
  const loaded = await loadPdf(input.original, input.password, false);
  const { doc } = loaded;
  const ctx = doc.context;
  const signed = isSigned(doc);
  const original = doc.getPages();
  const reorder = !!input.pages && !sameOrder(input.pages, original.length);
  const purge = reorder || input.removed.length > 0 || !!input.flatten;
  let xrefSize = -1;
  try {
    xrefSize = lastXref(input.original).size;
  } catch {
    /* damaged trailer: only a full rewrite can repair it */
  }
  const standalone = !!input.rewrite || !!input.flatten;
  const incremental = xrefSize >= 0 && !standalone && (signed || !purge);
  if (signed && !incremental)
    warnings.push(standalone ? 'This copy is not digitally signed: the original signatures only cover the original file.' : 'The signed file has a damaged structure: it was rewritten and its signatures are no longer valid.');
  // New objects must not reuse numbers the original's xref still lists.
  if (incremental) ctx.largestObjectNumber = Math.max(ctx.largestObjectNumber, xrefSize - 1);
  const snap = incremental ? snapshot(ctx) : null;

  // ---- 3a. merged sources (copied first so their fields can be filled below)
  const copied = new Map<string, PDFPage>();
  const sourceFields = new Map<number, Map<string, PDFRef>>();
  if (input.pages && reorder)
    for (const s of input.sources) {
      const want = [...new Set(input.pages.filter((e) => e.src === s.id && !e.blank).map((e) => e.index))];
      if (!want.length) continue;
      const src = (await loadPdf(s.bytes, s.password, true)).doc;
      const pages = await doc.copyPages(src, want);
      want.forEach((idx, k) => copied.set(`${s.id}:${idx}`, pages[k]));
      sourceFields.set(s.id, adoptFields(doc, pages));
    }

  // ---- 2. forms
  await fillFields(doc, input.fields, { sources: sourceFields }, raster, warnings);

  // ---- 3b. pages
  const byKey = new Map<number, PDFPage>();
  if (!input.pages) original.forEach((p, i) => byKey.set(i, p));
  else if (!reorder) {
    input.pages.forEach((e, i) => {
      const page = original[i];
      if (e.rotate) page.setRotation(degrees(norm(page.getRotation().angle + e.rotate)));
      byKey.set(e.key, page);
    });
  } else {
    const keptOriginals = new Set(input.pages.filter((e) => e.src === 0 && !e.blank).map((e) => e.index));
    const removed = new Set<PDFRef>();
    original.forEach((p, i) => {
      if (!keptOriginals.has(i)) removed.add(p.ref);
    });
    for (let i = doc.getPageCount() - 1; i >= 0; i--) doc.removePage(i);
    for (const e of input.pages) {
      let page: PDFPage | undefined;
      if (e.blank) page = doc.addPage([e.blank.w, e.blank.h]);
      else {
        page = e.src === 0 ? original[e.index] : copied.get(`${e.src}:${e.index}`);
        if (!page) {
          warnings.push(`Missing page ${e.src}:${e.index}`);
          continue;
        }
        doc.addPage(page);
      }
      if (e.rotate) page.setRotation(degrees(norm(page.getRotation().angle + e.rotate)));
      byKey.set(e.key, page);
    }
    pruneDestinations(doc, removed, doc.getPages());
  }

  // ---- 4. annotations
  const removedRefs = new Map<number, PDFRef[]>();
  for (const r of input.removed) {
    const ref = parseSourceId(r.sourceId);
    if (!ref) continue;
    if (!removedRefs.has(r.page)) removedRefs.set(r.page, []);
    removedRefs.get(r.page)!.push(ref);
  }
  for (const [key, refs] of removedRefs) {
    const page = byKey.get(key);
    if (page) removeAnnots(page, refs);
  }

  const burn = new Map<PDFPage, { ap: PDFRef; cm?: string }[]>();
  const addBurn = (page: PDFPage, ap: PDFRef, cm?: string) => {
    if (!burn.has(page)) burn.set(page, []);
    burn.get(page)!.push({ ap, cm });
  };
  if (input.annots.length) {
    const helv = await doc.embedFont(StandardFonts.Helvetica);
    const helvB = await doc.embedFont(StandardFonts.HelveticaBold);
    const fonts: AnnotFonts = {
      regular: helv,
      bold: helvB,
      res: ctx.obj({ Helv: helv.ref, HelvB: helvB.ref }),
      raster,
      warn: (m) => warnings.push(m),
    };
    for (const a of input.annots) {
      const page = byKey.get(a.page);
      if (!page) continue;
      try {
        const ap = appearanceStream(doc, a, fonts);
        if (input.flatten) addBurn(page, ap);
        else page.node.addAnnot(ctx.register(annotDict(doc, a, page, ap)));
      } catch (e) {
        warnings.push(`Annotation ${a.id} skipped: ${e instanceof Error ? e.message : String(e)}`);
      }
    }
  }
  if (input.flatten) flattenForms(doc, doc.getPages(), addBurn);
  for (const [page, items] of burn) burnIn(page, items);

  // ---- 5. write
  const crypto: Crypto | null = loaded.crypt ? { crypt: loaded.crypt, cipher: loaded.cipher, encryptRef: loaded.encryptRef } : null;
  let bytes: Uint8Array;
  if (incremental) {
    const refs = changedRefs(ctx, snap!);
    bytes = refs.length ? appendIncremental(input.original, ctx, refs, crypto) : input.original.slice();
  } else {
    collectGarbage(ctx);
    bytes = crypto ? writeFull(input.original, ctx, crypto) : await doc.save({ addDefaultPage: false, updateFieldAppearances: false });
  }
  return { bytes, warnings, mode: incremental ? 'incremental' : 'full', signed };
}
