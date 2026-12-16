import { describe, expect, it } from 'vitest';
import { OpcPackage } from '../../core/zip';
import { readDocx, readPackage } from './read-docx';
import { writeDocx } from './write-docx';
import { fixture } from './test-util';
import { StyleResolver } from '../model/styles';
import { ListLabeler } from '../model/numbering';
import { paragraphs } from '../model/document';
import { insertText } from '../model/edit';

/** invoice.docx with its body repeated `times` (≈ 3 pages each). */
function bigDocx(times: number): Uint8Array {
  const pkg = OpcPackage.read(fixture('invoice.docx'));
  const xml = pkg.text('word/document.xml')!;
  const start = xml.indexOf('<w:body>') + 8;
  const end = xml.lastIndexOf('<w:sectPr');
  const body = xml.slice(start, end);
  pkg.setText('word/document.xml', xml.slice(0, start) + body.repeat(times) + xml.slice(end));
  return pkg.write();
}

describe('performance (≈300 pages)', () => {
  const bytes = bigDocx(100);

  it('reads, resolves, numbers and writes a large document quickly', () => {
    readDocx(bytes); // warm up JIT
    let t = performance.now();
    const doc = readDocx(bytes);
    const read = performance.now() - t;
    const paras = [...paragraphs(doc.body.blocks)];
    expect(paras.length).toBeGreaterThan(7000);

    t = performance.now();
    const res = new StyleResolver(doc);
    for (const p of paras) {
      const rp = res.paragraph(p.props);
      for (const i of p.inlines) if (i.type === 'text') res.run(i.props, rp.styleId);
    }
    const resolve = performance.now() - t;

    t = performance.now();
    const labels = new ListLabeler(doc, res).all();
    const label = performance.now() - t;
    expect(labels.size).toBe(600);

    t = performance.now();
    const out = writeDocx(doc, { force: true });
    const write = performance.now() - t;
    expect(readPackage(OpcPackage.read(out)).body.blocks.length).toBe(doc.body.blocks.length);

    console.log(`docx perf: ${paras.length} paragraphs — read ${read.toFixed(0)}ms, resolve ${resolve.toFixed(0)}ms, labels ${label.toFixed(0)}ms, write ${write.toFixed(0)}ms`);
    // generous CI budgets (measured ~10x lower on a laptop)
    expect(read).toBeLessThan(1500);
    expect(resolve).toBeLessThan(300);
    expect(label).toBeLessThan(300);
    expect(write).toBeLessThan(2000);
  });

  it('a keystroke on a large document is O(paragraph), not O(document)', () => {
    const doc = readDocx(bytes);
    const p = [...paragraphs(doc.body.blocks)][5000];
    const t = performance.now();
    for (let i = 0; i < 1000; i++) insertText(doc, { para: p.id, offset: 3 }, 'x');
    const per = (performance.now() - t) / 1000;
    expect(per).toBeLessThan(0.5);
  });
});
