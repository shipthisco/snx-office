/**
 * pdf.js setup: parsing worker, off-main-thread renderer worker, and the binary assets (CMaps for
 * CJK text, standard fonts for non-embedded fonts, WASM image decoders) served through Vite so no
 * CDN is contacted. Everything is resolved lazily; nothing here runs until a PDF is opened.
 */
import { GlobalWorkerOptions, getDocument, PasswordResponses, type PDFDocumentProxy, type PDFDocumentLoadingTask } from 'pdfjs-dist';
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url&no-inline';
import rendererUrl from 'pdfjs-dist/build/pdf.renderer.min.mjs?url&no-inline';
import { resolveAssetUrl } from '../core/assets';

// Asset URL maps (strings only; the files are fetched on demand by pdf.js through our factory).
const cmaps = import.meta.glob('../../node_modules/pdfjs-dist/cmaps/*.bcmap', { query: '?url&no-inline', import: 'default', eager: true }) as Record<string, string>;
const fonts = import.meta.glob('../../node_modules/pdfjs-dist/standard_fonts/*.{pfb,ttf}', { query: '?url&no-inline', import: 'default', eager: true }) as Record<
  string,
  string
>;
// Image decoders only. pdf.js's QuickJS sandbox (quickjs-eval.*) runs JavaScript embedded in PDFs, which we do
// not support; shipping it also broke webpack-based hosts, which parse its emscripten loader.
const wasm = import.meta.glob(['../../node_modules/pdfjs-dist/wasm/*.{wasm,js}', '!**/quickjs-eval.*'], {
  query: '?url&no-inline',
  import: 'default',
  eager: true,
}) as Record<string, string>;

function byName(m: Record<string, string>): Map<string, string> {
  return new Map(Object.entries(m).map(([k, v]) => [k.slice(k.lastIndexOf('/') + 1), v]));
}

let assetMaps: Record<string, Map<string, string>> | null = null;
function assets(): Record<string, Map<string, string>> {
  return (assetMaps ??= { cMapUrl: byName(cmaps), standardFontDataUrl: byName(fonts), wasmUrl: byName(wasm) });
}

/** pdf.js asks the main thread for CMap / font / wasm bytes through this (useWorkerFetch: false). */
class SnxBinaryDataFactory {
  constructor(_opts: unknown) {}
  async fetch({ kind, filename }: { kind: string; filename: string }): Promise<Uint8Array> {
    const raw = assets()[kind]?.get(filename);
    if (!raw) throw new Error(`Missing pdf.js asset ${kind}/${filename}`);
    const url = resolveAssetUrl(raw);
    const resp = await fetch(url);
    if (!resp.ok) throw new Error(`Unable to load ${url}`);
    return new Uint8Array(await resp.arrayBuffer());
  }
}

let configured = false;
function configure(): void {
  if (configured) return;
  configured = true;
  GlobalWorkerOptions.workerSrc = resolveAssetUrl(workerUrl);
  // pdf.js 6 can rasterise in a second worker with OffscreenCanvas; frames come back as ImageBitmaps.
  // This keeps the main thread free while scrolling. pdf.js falls back to main-thread rendering itself.
  if (typeof OffscreenCanvas !== 'undefined') GlobalWorkerOptions.rendererSrc = resolveAssetUrl(rendererUrl);
}

export interface OpenOptions {
  /** Ask the user for a password. `retry` is true after a wrong one. Resolve null to cancel. */
  askPassword: (retry: boolean) => Promise<string | null>;
  /** Off-main-thread rendering (default true). */
  workerRendering?: boolean;
}

export class PasswordCancelled extends Error {
  constructor() {
    super('Password entry cancelled');
  }
}

export async function openPdf(data: Uint8Array, o: OpenOptions): Promise<{ doc: PDFDocumentProxy; task: PDFDocumentLoadingTask; password?: string }> {
  configure();
  const task = getDocument({
    // pdf.js transfers the buffer to its worker; hand it a copy so the caller's bytes stay usable.
    data: data.slice(),
    BinaryDataFactory: SnxBinaryDataFactory,
    useWorkerFetch: false,
    enableXfa: false,
    disableWorkerRendering: o.workerRendering === false,
  });
  let cancelled = false;
  let password: string | undefined;
  task.onPassword = (update: (pw: string) => void, reason: number) => {
    void o.askPassword(reason === PasswordResponses.INCORRECT_PASSWORD).then((pw) => {
      if (pw == null) {
        cancelled = true;
        void task.destroy();
      } else {
        password = pw;
        update(pw);
      }
    });
  };
  try {
    const doc = await task.promise;
    // Saving an encrypted file needs the password it was opened with (empty for restrictions-only files).
    return { doc, task, password };
  } catch (e) {
    if (cancelled) throw new PasswordCancelled();
    throw e;
  }
}

export { AnnotationMode, TextLayer, RenderingCancelledException } from 'pdfjs-dist';
export type { PDFDocumentProxy, PDFDocumentLoadingTask, PDFPageProxy, PageViewport, RenderTask } from 'pdfjs-dist';
