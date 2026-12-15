import { afterEach, describe, expect, it } from 'vitest';
import type { Block } from '../model';
import { insertText, splitParagraph, deleteRange, paragraphs } from '../model';
import { docWith, engineFor, para, table, words } from './test-doc';
import { FixedMeasurer } from './measure';
import { DocxEditor } from '../editor';

/** ≈300 pages built through the model API: headings, body paragraphs, a list-free table every few pages. */
function bigBlocks(pages: number): Block[] {
  const out: Block[] = [];
  for (let i = 0; i < pages; i++) {
    out.push(para(`Chapter ${i + 1}`, { styleId: 'Heading1' }));
    for (let k = 0; k < 5; k++) out.push(para(words(60, 'shipment')));
    if (i % 3 === 0) out.push(table([['Item', 'Qty', 'Price'], ['Steel', '4', '100'], ['Rope', '2', '30']], { header: 1 }));
  }
  return out;
}

const proc = (globalThis as { process?: { memoryUsage(): { heapUsed: number } } }).process;
const heapMb = (): number => (proc ? proc.memoryUsage().heapUsed / 1048576 : 0);

afterEach(() => {
  document.body.replaceChildren();
});

describe('large document performance (≈300 pages, model API)', () => {
  it('lays out 300+ pages quickly, with bounded memory, and an edit at page 150 re-lays out O(page)', () => {
    const blocks = bigBlocks(330);
    const doc = docWith(blocks);
    const heap0 = heapMb();
    // warm up (JIT) on a separate engine
    engineFor(docWith(bigBlocks(20))).layoutAll();

    const engine = engineFor(doc);
    let t = performance.now();
    engine.ensure(3);
    const first = performance.now() - t;
    t = performance.now();
    engine.layoutAll();
    const full = performance.now() - t;
    const pages = engine.pages.length;
    const heap = heapMb() - heap0;
    expect(pages).toBeGreaterThanOrEqual(300);

    // A keystroke in the middle: only the edited page (plus convergence) is re-laid out.
    const mid = [...paragraphs(doc.body.blocks)][Math.floor(blocks.length / 2) + 1];
    const old = engine.pages.slice();
    const times: number[] = [];
    for (let i = 0; i < 50; i++) {
      const r = insertText(doc, { para: mid.id, offset: 10 }, 'x');
      const t0 = performance.now();
      engine.invalidate(r.changes);
      engine.ensureFlat(engine.flatOf(mid.id));
      times.push(performance.now() - t0);
    }
    engine.layoutAll();
    let reused = 0;
    for (const p of engine.pages) if (old.includes(p)) reused++;
    // Enter / Backspace (structure changes) in the middle.
    const st: number[] = [];
    for (let i = 0; i < 20; i++) {
      const r = splitParagraph(doc, { para: mid.id, offset: 5 });
      const t0 = performance.now();
      engine.invalidate(r.changes);
      engine.ensureFlat(engine.flatOf(mid.id) + 1);
      st.push(performance.now() - t0);
      const np = r.caret!;
      const r2 = deleteRange(doc, { para: mid.id, offset: 5 }, np);
      const t1 = performance.now();
      engine.invalidate(r2.changes);
      engine.ensureFlat(engine.flatOf(mid.id));
      st.push(performance.now() - t1);
    }
    engine.layoutAll();
    expect(engine.pages.length).toBe(pages);
    times.sort((a, b) => a - b);
    st.sort((a, b) => a - b);
    const med = times[times.length >> 1];
    const smed = st[st.length >> 1];
    console.log(
      `docx layout perf: ${pages} pages — first screen ${first.toFixed(1)}ms, full ${full.toFixed(0)}ms (${(full / pages).toFixed(2)}ms/page), ` +
        `heap +${heap.toFixed(1)}MB; keystroke relayout median ${med.toFixed(2)}ms max ${times[times.length - 1].toFixed(2)}ms; ` +
        `enter/backspace median ${smed.toFixed(2)}ms; pages reused after typing ${reused}/${pages}`
    );
    expect(first).toBeLessThan(100);
    expect(full).toBeLessThan(3000); // generous for CI; ~10x lower on a laptop
    expect(med).toBeLessThan(8);
    expect(smed).toBeLessThan(10);
    expect(reused).toBeGreaterThan(pages * 0.9);
    expect(heap).toBeLessThan(400);
  });

  it('the editor only builds DOM for pages near the viewport (virtualization)', () => {
    const host = document.createElement('div');
    host.style.height = '800px';
    document.body.append(host);
    const ed = new DocxEditor(host, { measurer: new FixedMeasurer(0.5) });
    ed.setDocument(docWith(bigBlocks(320)));
    ed.engine!.layoutAll();
    const all = host.querySelectorAll('[data-testid="docx-page"]');
    expect(all.length).toBeGreaterThanOrEqual(300);
    let withContent = 0;
    for (const p of all) if (p.querySelector('.snx-docx-line')) withContent++;
    expect(withContent).toBeLessThanOrEqual(4);
    // Jump to the middle: content follows the viewport, the start is dropped.
    ed.view!.scrollToPage(150);
    withContent = 0;
    for (const p of all) if (p.querySelector('.snx-docx-line')) withContent++;
    expect(withContent).toBeLessThanOrEqual(12);
    expect(host.querySelectorAll('.snx-docx-line').length).toBeLessThan(800);
    ed.destroy();
  });
});
