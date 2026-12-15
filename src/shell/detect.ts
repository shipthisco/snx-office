import type { DocKind } from '../core/types';
import { unzipSync } from 'fflate';

/** Decide the kind from the file name, falling back to the bytes. */
export function detectKind(data: Uint8Array, fileName?: string): DocKind | null {
  const ext = fileName?.split('?')[0].split('.').pop()?.toLowerCase();
  if (ext === 'pdf') return 'pdf';
  if (ext === 'docx' || ext === 'docm' || ext === 'dotx') return 'docx';
  if (ext === 'xlsx' || ext === 'xlsm' || ext === 'xltx') return 'xlsx';
  if (data[0] === 0x25 && data[1] === 0x50 && data[2] === 0x44 && data[3] === 0x46) return 'pdf'; // %PDF
  if (data[0] === 0x50 && data[1] === 0x4b) {
    try {
      const names = Object.keys(unzipSync(data, { filter: (f) => f.name.startsWith('word/') || f.name.startsWith('xl/') }));
      if (names.some((n) => n.startsWith('word/'))) return 'docx';
      if (names.some((n) => n.startsWith('xl/'))) return 'xlsx';
    } catch {
      return null;
    }
  }
  return null;
}
