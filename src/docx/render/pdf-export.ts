/**
 * Offline PDF export with pdf-lib at the physical page size, without a print dialog or a server.
 * Default: vector pages (./pdf-vector) with real, selectable and searchable text. `raster: true` (or a
 * `rasterize` override) paints each page onto a canvas (./canvas-page) and embeds page images instead.
 * Pages are processed one at a time with a yield between them, so the UI stays responsive on long documents.
 */
import { PDFDocument } from 'pdf-lib';
import type { LayoutEngine, PageLayout } from '../layout';
import type { ImageStore } from './images';
import { drawText, paintPage } from './canvas-page';
import { VectorWriter, type VectorEnv } from './pdf-vector';
import type { DocxDocument } from '../model';
import type { Frag } from '../layout';

export interface PdfExportOptions {
  /** Canvas px per layout px (2 ≈ 192 dpi). */
  scale?: number;
  /** JPEG quality 0..1; set `png: true` for lossless pages. */
  quality?: number;
  png?: boolean;
  title?: string;
  onProgress?: (done: number, total: number) => void;
  /** Page images instead of vector text. */
  raster?: boolean;
  /** Rasterizer override (tests): returns encoded image bytes for a page. */
  rasterize?: (page: PageLayout) => Promise<{ bytes: Uint8Array; png: boolean }>;
}

function yieldToUi(): Promise<void> {
  return new Promise((r) => setTimeout(r, 0));
}

async function loadImages(pages: PageLayout[], store: ImageStore): Promise<Map<string, HTMLImageElement>> {
  const out = new Map<string, HTMLImageElement>();
  const want = new Set<string>();
  const scan = (lines: PageLayout['lines']): void => {
    for (const pl of lines) for (const f of pl.line.frags) if (f.kind === 'image' && f.img?.target) want.add(f.img.target);
  };
  for (const p of pages) {
    scan(p.lines);
    if (p.header) scan(p.header.flow.lines);
    if (p.footer) scan(p.footer.flow.lines);
    for (const f of p.floats ?? []) if (f.img.target) want.add(f.img.target);
  }
  await Promise.all(
    [...want].map(async (t) => {
      const url = store.url(t);
      if (!url) return;
      const img = new Image();
      img.src = url;
      try {
        await img.decode();
        out.set(t, img);
      } catch {
        /* undecodable image: drawn as a placeholder */
      }
    })
  );
  return out;
}

async function canvasBytes(canvas: HTMLCanvasElement, png: boolean, quality: number): Promise<Uint8Array> {
  const blob = await new Promise<Blob | null>((r) => canvas.toBlob(r, png ? 'image/png' : 'image/jpeg', quality));
  if (!blob) throw new Error('Could not encode a page image');
  return new Uint8Array(await blob.arrayBuffer());
}

/** Export the whole document as PDF bytes. */
export async function exportPdf(engine: LayoutEngine, images: ImageStore, opts: PdfExportOptions = {}): Promise<Uint8Array> {
  engine.layoutAll();
  const pages = engine.pages.slice();
  const scale = opts.scale ?? 2;
  const png = opts.png ?? false;
  const quality = opts.quality ?? 0.85;
  const pdf = await PDFDocument.create();
  if (opts.title) pdf.setTitle(opts.title);
  pdf.setProducer('snx-office');
  pdf.setCreator('snx-office');
  if (!opts.raster && !opts.rasterize) {
    const sectionCount = new Map<number, number>();
    for (const p of pages) sectionCount.set(p.section, (sectionCount.get(p.section) ?? 0) + 1);
    const writer = new VectorWriter(pdf, vectorEnv(engine.doc, images, pages.length, (s) => sectionCount.get(s) ?? 0));
    for (let i = 0; i < pages.length; i++) {
      await writer.addPage(pages[i]);
      opts.onProgress?.(i + 1, pages.length);
      if (i % 8 === 7) await yieldToUi();
    }
    return pdf.save();
  }
  let raster = opts.rasterize;
  if (!raster) {
    const decoded = await loadImages(pages, images);
    const sectionCount = new Map<number, number>();
    for (const p of pages) sectionCount.set(p.section, (sectionCount.get(p.section) ?? 0) + 1);
    const env = { image: (t: string | undefined) => (t ? decoded.get(t) ?? null : null), numPages: pages.length, sectionPages: (s: number) => sectionCount.get(s) ?? 0 };
    const canvas = document.createElement('canvas');
    raster = async (p) => {
      canvas.width = Math.ceil(p.width * scale);
      canvas.height = Math.ceil(p.height * scale);
      const ctx = canvas.getContext('2d');
      if (!ctx) throw new Error('Canvas is not available');
      paintPage(ctx, p, env, scale);
      return { bytes: await canvasBytes(canvas, png, quality), png };
    };
  }
  for (let i = 0; i < pages.length; i++) {
    const p = pages[i];
    const r = await raster(p);
    const img = r.png ? await pdf.embedPng(r.bytes) : await pdf.embedJpg(r.bytes);
    // Layout px are CSS px (96/in); PDF points are 72/in.
    const w = (p.width * 72) / 96;
    const h = (p.height * 72) / 96;
    const page = pdf.addPage([w, h]);
    page.drawImage(img, { x: 0, y: 0, width: w, height: h });
    opts.onProgress?.(i + 1, pages.length);
    if (i % 4 === 3) await yieldToUi();
  }
  return pdf.save();
}

function makeCanvas(w: number, h: number): { canvas: HTMLCanvasElement; ctx: CanvasRenderingContext2D } | null {
  if (typeof document === 'undefined') return null;
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.ceil(w));
  canvas.height = Math.max(1, Math.ceil(h));
  let ctx: CanvasRenderingContext2D | null = null;
  try {
    ctx = canvas.getContext('2d');
  } catch {
    ctx = null;
  }
  return ctx ? { canvas, ctx } : null;
}

function vectorEnv(doc: DocxDocument, images: ImageStore, numPages: number, sectionPages: (s: number) => number): VectorEnv {
  const SNAP = 3; // raster scale for text the standard fonts cannot encode
  return {
    numPages,
    sectionPages,
    imageBytes(target) {
      const bytes = doc.media.get(target) ?? doc.pkg.bytes(target);
      if (!bytes) return null;
      const ext = target.split('.').pop()?.toLowerCase() ?? '';
      return { bytes, kind: ext === 'png' ? 'png' : ext === 'jpg' || ext === 'jpeg' ? 'jpg' : 'other' };
    },
    async convertImage(target) {
      const url = images.url(target);
      if (!url || typeof Image === 'undefined') return null;
      const img = new Image();
      img.src = url;
      try {
        await img.decode();
      } catch {
        return null;
      }
      const c = makeCanvas(img.naturalWidth, img.naturalHeight);
      if (!c) return null;
      c.ctx.drawImage(img, 0, 0);
      return canvasBytes(c.canvas, true, 1);
    },
    async rasterFrag(f: Frag, text: string) {
      const font = f.font;
      const top = font.drawAscent + Math.max(0, f.shift) + 2;
      const h = top + font.drawDescent + Math.max(0, -f.shift) + 2;
      const c = makeCanvas(f.w * SNAP, h * SNAP);
      if (!c) return null;
      c.ctx.scale(SNAP, SNAP);
      c.ctx.textBaseline = 'alphabetic';
      // Underline/strike are drawn as vectors by the caller.
      const plain = { ...f, run: { ...f.run, underline: null, strike: false, dstrike: false, highlight: null, shdFill: null }, href: undefined, rev: undefined };
      drawText(c.ctx, plain, text, 0, top);
      return { png: await canvasBytes(c.canvas, true, 1), w: f.w, h, top };
    },
  };
}
