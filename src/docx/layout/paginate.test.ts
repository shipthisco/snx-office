import { describe, expect, it } from 'vitest';
import { docWith, engineFor, para, table, words } from './test-doc';
import type { Block, DocxDocument, Paragraph } from '../model';
import { insertText, paragraphs, splitParagraph, deleteRange } from '../model';
import { readDocx } from '../io';
import { OpcPackage } from '../../core/zip';
import { fixture } from '../io/test-util';
import { LayoutEngine } from './engine';
import { FixedMeasurer } from './measure';
import type { PageLayout } from './types';

function signature(pages: PageLayout[]): string {
  return pages
    .map((p) => `${p.index}#${p.number}:` + p.lines.map((l) => `${l.pl.para.id}[${l.line.start},${l.line.end})@${l.y.toFixed(2)}`).join(' '))
    .join('\n');
}

function freshPages(doc: DocxDocument): PageLayout[] {
  const e = engineFor(doc);
  e.layoutAll();
  return e.pages;
}

describe('pagination', () => {
  it('fills pages within their margins and keeps every line exactly once', () => {
    const blocks: Block[] = [];
    for (let i = 0; i < 120; i++) blocks.push(para(`P${i} ` + words(30)));
    const doc = docWith(blocks);
    const e = engineFor(doc);
    e.layoutAll();
    expect(e.done).toBe(true);
    expect(e.pages.length).toBeGreaterThan(5);
    const seen = new Map<string, number>();
    for (const p of e.pages) {
      expect(p.lines.length).toBeGreaterThan(0);
      for (const l of p.lines) {
        expect(l.y).toBeGreaterThanOrEqual(p.top - 0.01);
        expect(l.y + l.line.height).toBeLessThanOrEqual(p.bottom + 0.01);
        const k = l.pl.para.id + ':' + l.line.start;
        seen.set(k, (seen.get(k) ?? 0) + 1);
      }
    }
    let total = 0;
    for (const b of blocks) total += e.blocks.para(b as Paragraph, 624).lines.length;
    expect(seen.size).toBe(total);
    expect([...seen.values()].every((v) => v === 1)).toBe(true);
    expect(e.pages.map((p) => p.number)).toEqual(e.pages.map((_, i) => i + 1));
  });

  it('moves a keepNext heading with the next paragraph and honours page breaks', () => {
    const blocks: Block[] = [];
    for (let i = 0; i < 33; i++) blocks.push(para('line ' + i));
    const h = para('Heading', { styleId: 'Heading1' });
    const body = para(words(40));
    blocks.push(h, body);
    const doc = docWith(blocks);
    const pages = freshPages(doc);
    const pageOf = (id: string) => pages.findIndex((p) => p.lines.some((l) => l.pl.para.id === id));
    expect(pageOf(h.id)).toBe(pageOf(body.id));
    expect(pageOf(h.id)).toBe(1);

    const pb = para('', { pageBreakBefore: true });
    const doc2 = docWith([para('a'), pb, para('b')]);
    expect(freshPages(doc2).length).toBe(2);
  });

  it('applies widow/orphan control', () => {
    const blocks: Block[] = [];
    for (let i = 0; i < 31; i++) blocks.push(para('x' + i, { spacing: { after: 0, line: 240, lineRule: 'auto' } }));
    const long = para(words(14 * 6), { spacing: { after: 0, line: 240, lineRule: 'auto' } }); // 6 lines
    blocks.push(long);
    const pages = freshPages(docWith(blocks));
    for (const p of pages) {
      const n = p.lines.filter((l) => l.pl.para === long).length;
      if (n) expect(n).toBeGreaterThanOrEqual(2);
    }
  });

  it('splits tables between rows and repeats header rows', () => {
    const rows = [['Item', 'Qty']];
    for (let i = 0; i < 80; i++) rows.push([`Row ${i}`, String(i)]);
    const t = table(rows, { header: 1 });
    const doc = docWith([para('before'), t, para('after')]);
    const pages = freshPages(doc);
    expect(pages.length).toBeGreaterThanOrEqual(2);
    const headerCell = t.rows[0].cells[0].blocks[0] as Paragraph;
    for (const p of pages) {
      if (!p.lines.some((l) => l.pl.para.id !== headerCell.id && /Row/.test(JSON.stringify(l.pl.para.inlines)))) continue;
      // Every page that shows table rows starts the table part with the header row.
      const first = p.lines.find((l) => l.pl.para.id === headerCell.id || /Row/.test(JSON.stringify(l.pl.para.inlines)));
      expect(first!.pl.para.id).toBe(headerCell.id);
      for (const l of p.lines) expect(l.y + l.line.height).toBeLessThanOrEqual(p.bottom + 0.01);
    }
    // Borders and cell positions: decor lines exist on every page with rows.
    expect(pages[1].decor.some((d) => d.t === 'line')).toBe(true);
  });

  it('splits a row taller than a page at line boundaries', () => {
    const t = table([[words(14 * 80)]]);
    const doc = docWith([t, para('end')]);
    const pages = freshPages(doc);
    expect(pages.length).toBeGreaterThanOrEqual(2);
    const cellPara = t.rows[0].cells[0].blocks[0] as Paragraph;
    let lines = 0;
    for (const p of pages) {
      for (const l of p.lines) {
        if (l.pl.para === cellPara) {
          lines++;
          expect(l.y + l.line.height).toBeLessThanOrEqual(p.bottom + 0.01);
        }
      }
    }
    expect(lines).toBe(80);
  });

  it('lays out invoice.docx: header, footer, page fields, lists, table, image', () => {
    const doc = readDocx(fixture('invoice.docx'));
    const e = engineFor(doc);
    e.layoutAll();
    expect(e.pages.length).toBeGreaterThanOrEqual(2);
    const p0 = e.pages[0];
    expect(p0.header?.flow.lines.length).toBeGreaterThan(0);
    expect(p0.footer?.flow.lines.length).toBeGreaterThan(0);
    const frags = e.pages.flatMap((p) => p.lines.flatMap((l) => l.line.frags));
    expect(frags.some((f) => f.kind === 'label' && f.text === '•')).toBe(true);
    expect(frags.some((f) => f.kind === 'label' && f.text === '1.')).toBe(true);
    expect(frags.some((f) => f.kind === 'image')).toBe(true);
    expect(e.pages.some((p) => p.decor.some((d) => d.t === 'line'))).toBe(true);
    const allText = frags.filter((f) => f.kind === 'text').map((f) => f.text).join('');
    expect(allText).toContain('Commercial Invoice');
    expect(allText).toContain('Payment');
  });
});

describe('incremental layout', () => {
  function bigDoc(n: number): DocxDocument {
    const blocks: Block[] = [];
    for (let i = 0; i < n; i++) blocks.push(para(`P${i} ` + words(10 + (i % 25))));
    return docWith(blocks);
  }

  it('re-lays out from the edit, reuses unchanged later pages, and matches a fresh layout', () => {
    const doc = bigDoc(600);
    const e = engineFor(doc);
    e.layoutAll();
    const before = e.pages.slice();
    const target = [...paragraphs(doc.body.blocks)][40];
    const r = insertText(doc, { para: target.id, offset: 3 }, 'inserted words here ');
    e.invalidate(r.changes);
    e.ensure(e.pages.length + 1);
    expect(e.done).toBe(true);
    expect(signature(e.pages)).toBe(signature(freshPages(doc)));
    // Most later pages are the very same objects (converged), not recomputed.
    const reused = e.pages.filter((p) => before.includes(p)).length;
    expect(reused).toBeGreaterThan(before.length / 2);
  });

  it('handles splits and deletions (structure changes) correctly', () => {
    const doc = bigDoc(300);
    const e = engineFor(doc);
    e.layoutAll();
    const ps = [...paragraphs(doc.body.blocks)];
    let r = splitParagraph(doc, { para: ps[20].id, offset: 5 });
    e.invalidate(r.changes);
    e.layoutAll();
    expect(signature(e.pages)).toBe(signature(freshPages(doc)));
    r = deleteRange(doc, { para: ps[50].id, offset: 2 }, { para: ps[53].id, offset: 4 });
    e.invalidate(r.changes);
    e.layoutAll();
    expect(signature(e.pages)).toBe(signature(freshPages(doc)));
  });

  it('accepts edits while a background pass is still running', () => {
    const doc = bigDoc(400);
    const e = engineFor(doc);
    e.ensure(3);
    expect(e.done).toBe(false);
    const ps = [...paragraphs(doc.body.blocks)];
    let r = insertText(doc, { para: ps[2].id, offset: 0 }, words(30) + ' ');
    e.invalidate(r.changes);
    e.ensure(6);
    r = insertText(doc, { para: ps[300].id, offset: 0 }, words(50) + ' ');
    e.invalidate(r.changes);
    e.layoutAll();
    expect(signature(e.pages)).toBe(signature(freshPages(doc)));
  });

  it('is fast: ~300 pages lay out quickly and a keystroke re-lays out O(page)', () => {
    const pkg = OpcPackage.read(fixture('invoice.docx'));
    const xml = pkg.text('word/document.xml')!;
    const s = xml.indexOf('<w:body>') + 8;
    const end = xml.lastIndexOf('<w:sectPr');
    pkg.setText('word/document.xml', xml.slice(0, s) + xml.slice(s, end).repeat(100) + xml.slice(end));
    const doc = readDocx(pkg.write());
    const m = new FixedMeasurer(0.5);
    let t = performance.now();
    const e = new LayoutEngine(doc, { measurer: m });
    e.ensure(2);
    const first = performance.now() - t;
    t = performance.now();
    e.layoutAll();
    const all = performance.now() - t;
    expect(e.pages.length).toBeGreaterThan(200);
    const ps = [...paragraphs(doc.body.blocks)];
    const target = ps[Math.floor(ps.length / 2)];
    const times: number[] = [];
    for (let i = 0; i < 50; i++) {
      const r = insertText(doc, { para: target.id, offset: 2 }, 'x');
      t = performance.now();
      e.invalidate(r.changes);
      e.ensure(e.pages.length);
      times.push(performance.now() - t);
      expect(e.done).toBe(true);
    }
    times.sort((a, b) => a - b);
    const median = times[times.length >> 1];
    console.log(`docx layout: ${e.pages.length} pages — first 2 pages ${first.toFixed(1)}ms, all ${all.toFixed(0)}ms, keystroke median ${median.toFixed(2)}ms`);
    expect(first).toBeLessThan(200);
    expect(median).toBeLessThan(8);
  });
});
