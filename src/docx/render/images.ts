/** Object URLs for document media, created on first use and revoked on destroy. */
import type { DocxDocument } from '../model';

const MIME: Record<string, string> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  tif: 'image/tiff',
  tiff: 'image/tiff',
};

export class ImageStore {
  private urls = new Map<string, string | null>();

  constructor(private doc: DocxDocument) {}

  /** URL for a package media path, or null when it is missing or a format browsers cannot draw (EMF/WMF). */
  url(target: string | undefined): string | null {
    if (!target) return null;
    let u = this.urls.get(target);
    if (u !== undefined) return u;
    u = null;
    const ext = target.split('.').pop()?.toLowerCase() ?? '';
    const mime = MIME[ext];
    const bytes = this.doc.media.get(target) ?? this.doc.pkg.bytes(target);
    if (mime && bytes && typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
      try {
        u = URL.createObjectURL(new Blob([bytes as BlobPart], { type: mime }));
      } catch {
        u = null;
      }
    }
    this.urls.set(target, u);
    return u;
  }

  destroy(): void {
    for (const u of this.urls.values()) if (u) URL.revokeObjectURL(u);
    this.urls.clear();
  }
}
