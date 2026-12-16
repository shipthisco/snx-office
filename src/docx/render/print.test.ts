import { describe, expect, it } from 'vitest';
import { buildPrintDocument } from './print';
import { ImageStore } from './images';
import { docWith, engineFor, para, words } from '../layout/test-doc';

describe('buildPrintDocument', () => {
  it('gives each paper size its own named @page so landscape pages print landscape', () => {
    const doc = docWith(Array.from({ length: 80 }, () => para(words(40))));
    const engine = engineFor(doc);
    engine.layoutAll();
    expect(engine.pages.length).toBeGreaterThan(2);
    // Simulate a landscape section on the later pages.
    const pages = engine.pages.map((p, i) => (i >= 2 ? { ...p, width: p.height, height: p.width } : p));
    const iframe = document.createElement('iframe');
    document.body.append(iframe);
    const d = iframe.contentDocument!;
    buildPrintDocument(d, pages, { images: new ImageStore(doc), numPages: () => pages.length, sectionPages: () => 1 }, '', 't');
    const css = d.head.querySelector('style')!.textContent!;
    expect(css).toContain('@page snx-sz0{size:8.5000in 11.0000in;margin:0}');
    expect(css).toContain('@page snx-sz1{size:11.0000in 8.5000in;margin:0}');
    const els = Array.from(d.querySelectorAll<HTMLElement>('.snx-docx-print-page'));
    expect(els[0].dataset['size']).toBe('snx-sz0');
    expect(els[2].dataset['size']).toBe('snx-sz1');
    expect(els[2].getAttribute('style')).toContain('page: snx-sz1');
    iframe.remove();
  });
});
