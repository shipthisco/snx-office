/**
 * Where the library's runtime assets (pdf.js workers, CMaps, standard fonts, wasm decoders, the PDF
 * save worker) are fetched from. By default they resolve relative to the library's own module URL
 * (`new URL('assets/…', import.meta.url)`), which works when `dist/` is served as-is. Hosts whose
 * bundler relocates the JS (Angular, webpack) copy `dist/assets/` somewhere public and call
 * `setAssetBaseUrl('/snx-office-assets/')` once before opening a PDF.
 */
let assetBase: string | null = null;

export function setAssetBaseUrl(url: string | null): void {
  assetBase = url == null ? null : url.endsWith('/') ? url : url + '/';
}

export function getAssetBaseUrl(): string | null {
  return assetBase;
}

/** Map a bundler-produced asset URL to the configured base (keeps the hashed file name). */
export function resolveAssetUrl(url: string): string {
  if (!assetBase || url.startsWith('data:') || url.startsWith('blob:')) return url;
  const clean = url.split(/[?#]/)[0];
  return assetBase + clean.slice(clean.lastIndexOf('/') + 1);
}
