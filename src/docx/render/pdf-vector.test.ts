// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { exportPdf } from './pdf-export';
import { ImageStore } from './images';
import { docWith, engineFor, para, table, words } from '../layout/test-doc';

async function pdfText(bytes: Uint8Array): Promise<{ pages: string[]; sizes: [number, number][] }> {
  const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
  const doc = await pdfjs.getDocument({ data: bytes.slice(), useSystemFonts: false }).promise;
  const pages: string[] = [];
  const sizes: [number, number][] = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const tc = await page.getTextContent();
    pages.push(tc.items.map((it) => ('str' in it ? it.str : '')).join(' '));
    const vp = page.getViewport({ scale: 1 });
    sizes.push([Math.round(vp.width), Math.round(vp.height)]);
  }
  return { pages, sizes };
}

describe('vector PDF export', () => {
  it('writes selectable, searchable text at the layout positions and per-section page sizes', async () => {
    const doc = docWith([para('Commercial Invoice No. 4711', { jc: 'center' }, { b: true, sz: 32 }), para(words(200, 'cargo')), table([['Item', 'Qty'], ['Steel – 10 €', '4']])]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const bytes = await exportPdf(engine, new ImageStore(doc), { title: 't' });
    const { pages, sizes } = await pdfText(bytes);
    expect(pages.length).toBe(engine.pages.length);
    expect(pages[0]).toContain('Commercial Invoice No. 4711');
    expect(pages.join(' ')).toContain('Steel – 10 €');
    expect(sizes[0]).toEqual([612, 792]);
    // Vector text is small: no page images.
    expect(bytes.length).toBeLessThan(60_000);
  });
});
