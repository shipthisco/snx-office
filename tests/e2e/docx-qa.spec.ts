/** Regression tests for docx QA findings: multi-paragraph replace, cross-page caret, print/PDF, RTL, floats, perf. */
import { test, expect, type Page } from '@playwright/test';
import { PDFDocument } from 'pdf-lib';
import { gotoDemo, openFile, openFixture, pageErrors, report, saveDownload, stats } from './helpers';
import { anchorBody, bigTableBody, manyParagraphsBody, mixedBody, openGenerated, rtlBody } from './docx-gen';

const bodyTexts = (page: Page): Promise<string[]> =>
  page.evaluate(() => {
    const out: string[] = [];
    type N = { type: string; text?: string; inlines?: N[]; children?: N[] };
    const text = (l: N[]): string => l.map((x) => (x.type === 'text' ? x.text : x.children ? text(x.children) : '')).join('');
    for (const b of window.snxHost.editor.doc.body.blocks as N[]) if (b.type === 'p') out.push(text(b.inlines!));
    return out;
  });

async function clickText(page: Page, text: string, end = false): Promise<void> {
  const line = page.locator('[data-testid=docx-page] .snx-docx-line', { hasText: text }).first();
  const box = (await line.boundingBox())!;
  await page.mouse.click(end ? box.x + box.width - 2 : box.x + 3, box.y + box.height / 2);
}

test.describe('docx QA regressions', () => {
  test.beforeEach(async ({ page }) => {
    await page.setViewportSize({ width: 1400, height: 950 });
    await gotoDemo(page);
  });

  test('Select All + type and Shift+Down + Backspace replace across paragraphs, repaint and undo', async ({ page }) => {
    await openFixture(page, 'simple.docx');
    const before = await bodyTexts(page);
    expect(before.length).toBeGreaterThan(1);
    await clickText(page, 'Hello');
    await page.keyboard.press('ControlOrMeta+a');
    await page.keyboard.type('X');
    expect(await bodyTexts(page)).toEqual(['X']);
    const first = page.locator('[data-testid=docx-page][data-page="0"]');
    await expect(first).not.toContainText('Second');
    await expect(page.getByTestId('docx-tb-undo')).toBeEnabled();
    await page.keyboard.type('YZ');
    expect(await bodyTexts(page)).toEqual(['XYZ']);
    await page.keyboard.press('ControlOrMeta+z');
    await page.keyboard.press('ControlOrMeta+z');
    expect(await bodyTexts(page)).toEqual(before);
    // Shift+ArrowDown then Backspace.
    await clickText(page, 'Hello');
    await page.keyboard.press('Shift+ArrowDown');
    await page.keyboard.press('Backspace');
    expect((await bodyTexts(page)).length).toBe(before.length - 1);
    await expect(first).toContainText((await bodyTexts(page))[0].slice(0, 5));
    expect(pageErrors(page)).toEqual([]);
  });

  test('a host with its own toolbar draws a change for a mark, hears pages and refusals, and saves only what was typed', async ({ page }) => {
    await page.evaluate(() => {
      Object.assign(window.snxHost, { author: 'Ana', track: true, hideToolbar: true, heard: [] });
      for (const type of ['snx-page', 'snx-refused']) window.snxHost.addEventListener(type, (e: Event) => window.snxHost.heard.push((e as CustomEvent).detail));
    });
    await openFixture(page, 'simple.docx');
    await expect(page.locator('.snx-toolbar, .snx-statusbar')).toHaveCount(0);
    const [text] = await bodyTexts(page);
    await page.evaluate((quote) => window.snxHost.editor.review.setMarks([{ id: 'liability', quote, color: 'orange', change: { text: 'Our wording' } }]), text);
    await expect(page.locator('.snx-docx-del')).toHaveText(text);
    await expect(page.locator('.snx-docx-ins')).toHaveText('Our wording');
    expect(await page.evaluate(() => window.snxHost.editor.isDirty())).toBe(false);
    await clickText(page, 'Our wording');
    await page.keyboard.press('ArrowRight');
    await page.keyboard.type('x');
    expect(await page.evaluate(() => window.snxHost.heard)).toEqual([{ page: 1, pages: 1 }, { id: 'liability' }]);
    await clickText(page, 'Second', true);
    await page.keyboard.type(' typed');
    const path = await saveDownload(page, 'simple.docx');
    await openFile(page, path);
    await expect(page.locator('.snx-docx-ins')).toHaveText(' typed');
    await expect(page.locator('.snx-docx-del')).toHaveCount(0);
    expect(pageErrors(page)).toEqual([]);
  });

  test('ArrowDown / ArrowUp cross page boundaries', async ({ page }) => {
    await openGenerated(page, 'paras.docx', manyParagraphsBody(300));
    await clickText(page, 'p0 line');
    for (let i = 0; i < 70; i++) await page.keyboard.press('ArrowDown');
    const down = await page.evaluate(() => ({ page: window.snxHost.editor.selPage, para: window.snxHost.editor.sel.focus.para }));
    expect(down.page).toBeGreaterThan(0);
    const idx = await page.evaluate((id) => (window.snxHost.editor.doc.body.blocks as { id: string }[]).findIndex((b) => b.id === id), down.para);
    expect(idx).toBe(70);
    for (let i = 0; i < 70; i++) await page.keyboard.press('ArrowUp');
    expect(await page.evaluate(() => window.snxHost.editor.selPage)).toBe(0);
    expect(pageErrors(page)).toEqual([]);
  });

  test('print gives landscape pages landscape sheets', async ({ page, browser }) => {
    await openGenerated(page, 'mixed.docx', mixedBody());
    await page.getByTestId('docx-print').click();
    const frame = page.getByTestId('docx-print-frame');
    await expect(frame).toBeAttached();
    const html = await page.evaluate(() => (document.querySelector('[data-testid=docx-print-frame]') as HTMLIFrameElement).contentDocument!.documentElement.outerHTML);
    expect(html).toContain('size:11.0000in 8.5000in');
    const p2 = await browser.newPage();
    await p2.setContent(html);
    const pdf = await PDFDocument.load(await p2.pdf({ preferCSSPageSize: true }));
    const sizes = pdf.getPages().map((pg) => pg.getSize()).map((s) => [Math.round(s.width), Math.round(s.height)]);
    await p2.close();
    expect(sizes.length).toBe(8);
    expect(sizes[0]).toEqual([612, 792]);
    expect(sizes[6]).toEqual([792, 612]);
    expect(sizes[7]).toEqual([792, 612]);
  });

  test('Export PDF has searchable vector text and per-section page sizes', async ({ page }) => {
    await openGenerated(page, 'mixed.docx', mixedBody());
    const dl = page.waitForEvent('download');
    await page.getByTestId('docx-tb-export').selectOption('pdf');
    expect((await dl).suggestedFilename()).toMatch(/\.pdf$/);
    // The same export, inspected in the page: page sizes (pdf-lib) and extractable text (pdf.js).
    const res = await page.evaluate(async () => {
      const bytes = (await window.snxHost.editor.export('pdf')) as Uint8Array;
      const pdfjs = await import('/node_modules/pdfjs-dist/build/pdf.mjs' as string);
      pdfjs.GlobalWorkerOptions.workerSrc = '/node_modules/pdfjs-dist/build/pdf.worker.mjs';
      const doc = await pdfjs.getDocument({ data: bytes.slice() }).promise;
      const text: string[] = [];
      const sizes: number[][] = [];
      for (let i = 1; i <= doc.numPages; i++) {
        const pg = await doc.getPage(i);
        const vp = pg.getViewport({ scale: 1 });
        sizes.push([Math.round(vp.width), Math.round(vp.height)]);
        const tc = await pg.getTextContent();
        text.push(tc.items.map((it: { str?: string }) => it.str ?? '').join(' '));
      }
      return { size: bytes.length, text, sizes };
    });
    expect(res.sizes[0]).toEqual([612, 792]);
    expect(res.sizes[res.sizes.length - 1]).toEqual([792, 612]);
    expect(res.text[0]).toContain('Portrait page 1');
    expect(res.text[res.text.length - 1]).toContain('Landscape second page');
    report('docx export pdf bytes (8 pages)', res.size);
    expect(res.size).toBeLessThan(300_000);
  });

  test('right-to-left paragraphs are right-aligned with mixed text in visual order', async ({ page }) => {
    await openGenerated(page, 'rtl.docx', rtlBody());
    const geo = await page.evaluate(() => {
      const pageEl = document.querySelector('[data-testid=docx-page][data-page="0"]')!.getBoundingClientRect();
      const lines = [...document.querySelectorAll('[data-page="0"] .snx-docx-content > .snx-docx-line')];
      const spans = (i: number) => [...lines[i].querySelectorAll('span')].map((s) => ({ r: s.getBoundingClientRect(), t: s.textContent ?? '', dir: (s as HTMLElement).style.direction }));
      return { pageLeft: pageEl.left, pageRight: pageEl.right, ltr: spans(0), rtl: spans(1) };
    });
    // 1in margins at 100% zoom: text area right edge 96px from the page edge.
    const right = Math.max(...geo.rtl.map((s) => s.r.right));
    expect(Math.abs(geo.pageRight - 96 - right)).toBeLessThan(3);
    const first = geo.rtl.find((s) => s.t.startsWith('هذا'))!;
    expect(first.dir).toBe('rtl');
    expect(Math.abs(first.r.right - right)).toBeLessThan(2);
    const num = geo.rtl.find((s) => s.t.includes('123'))!;
    const eng = geo.rtl.find((s) => s.t.includes('English'))!;
    expect(num.r.left).toBeGreaterThan(eng.r.right - 1);
    expect(Math.min(...geo.ltr.map((s) => s.r.left)) - geo.pageLeft).toBeLessThan(100);
    // Home on the RTL line puts the caret at the right edge.
    await clickText(page, 'English', false);
    await page.keyboard.press('Home');
    const caret = await page.locator('.snx-docx-caret').boundingBox();
    expect(Math.abs(caret!.x - right)).toBeLessThan(4);
    expect(pageErrors(page)).toEqual([]);
  });

  test('anchored logo sits at the right margin and text wraps beside it', async ({ page }) => {
    await openGenerated(page, 'anchor.docx', anchorBody(), true);
    const img = page.locator('[data-page="0"] img.snx-docx-float');
    await expect(img).toHaveCount(1);
    const box = (await img.boundingBox())!;
    const pg = (await page.locator('[data-testid=docx-page][data-page="0"]').boundingBox())!;
    expect(Math.abs(pg.x + pg.width - 96 - (box.x + box.width))).toBeLessThan(3);
    const line = (await page.locator('[data-page="0"] .snx-docx-line', { hasText: 'Invoice text' }).first().boundingBox())!;
    const spanRight = await page.evaluate(() => Math.max(...[...document.querySelectorAll('[data-page="0"] .snx-docx-line')].slice(0, 2).flatMap((l) => [...l.querySelectorAll('span')].map((s) => s.getBoundingClientRect().right))));
    expect(spanRight).toBeLessThan(box.x);
    expect(line.y).toBeLessThan(box.y + box.height);
    expect(pageErrors(page)).toEqual([]);
  });

  test('typing in a 4000-row table stays within the keystroke budget', async ({ page }) => {
    await openGenerated(page, 'table.docx', bigTableBody(4000));
    await page.waitForFunction(() => window.snxHost.editor.engine.done, undefined, { timeout: 60000 });
    await clickText(page, 'r0c0');
    await page.keyboard.press('End');
    const ms: number[] = [];
    for (let i = 0; i < 20; i++) {
      await page.keyboard.type('x');
      ms.push(await page.evaluate(() => window.snxHost.editor.lastEditMs));
    }
    const s = stats(ms);
    report('docx 4000-row table typing lastEditMs', s);
    expect(s.median).toBeLessThan(16);
    expect(pageErrors(page)).toEqual([]);
  });
});
