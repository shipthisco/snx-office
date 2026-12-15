/* Regression tests for the PDF editor QA findings (encrypted saves, password dialog, tools, forms, pages). */
import { test, expect, type Page, type Download } from '@playwright/test';
import { gotoDemo, openFile, saveDownload, pageErrors } from './helpers';

const DATA = 'src/pdf/save/testdata/';

async function drag(page: Page, a: [number, number], b: [number, number]): Promise<void> {
  await page.mouse.move(...a);
  await page.mouse.down();
  await page.mouse.move(...b, { steps: 8 });
  await page.mouse.up();
}

async function pageBox(page: Page, n = 0) {
  const box = (await page.getByTestId('pdf-page').nth(n).boundingBox())!;
  return { box, P: (fx: number, fy: number): [number, number] => [box.x + fx * box.width, box.y + fy * box.height] };
}

/** Opens a password-protected file by really clicking the dialog's Open button. */
async function openWithPassword(page: Page, path: string, password: string): Promise<void> {
  await page.evaluate(() => {
    window.__snxPainted = undefined;
    window.snxHost.addEventListener('snx-ready', () => (window.__snxPainted = performance.now()), { once: true });
  });
  await page.setInputFiles('[data-testid=file-input]', path);
  await page.getByTestId('pdf-password').fill(password);
  await page.getByTestId('pdf-password-submit').click();
  await page.waitForFunction(() => window.__snxPainted !== undefined, undefined, { timeout: 30000 });
}

const authoredKinds = (page: Page) => page.evaluate(() => (window.snxHost.editor.session.store.authored() as { kind: string }[]).map((a) => a.kind));

function captureErrors(page: Page): Promise<void> {
  return page.evaluate(() => {
    (window as unknown as { __errs: string[] }).__errs = [];
    window.snxHost.addEventListener('snx-error', (e: Event) => (window as unknown as { __errs: string[] }).__errs.push((e as CustomEvent).detail.message));
  });
}

test.describe('pdf QA fixes', () => {
  test.beforeEach(async ({ page }) => {
    await page.setViewportSize({ width: 1400, height: 950 });
    await gotoDemo(page);
  });

  test('password dialog buttons are clickable and laid out', async ({ page }) => {
    await page.setInputFiles('[data-testid=file-input]', DATA + 'encrypted.pdf');
    const submit = page.getByTestId('pdf-password-submit');
    await expect(submit).toBeVisible();
    // The form is a normal block, not the absolutely positioned AcroForm overlay.
    const pos = await page.$eval('[data-testid=pdf-password-dialog] form', (f) => getComputedStyle(f).position);
    expect(pos).toBe('static');
    const title = (await page.locator('.snx-pdf-dialog-title').boundingBox())!;
    const prompt = (await page.locator('[data-testid=pdf-password-dialog] form p').boundingBox())!;
    expect(prompt.y).toBeGreaterThanOrEqual(title.y + title.height - 1);
    await page.getByTestId('pdf-password').fill('wrong');
    await submit.click();
    await expect(page.locator('[data-testid=pdf-password-dialog] [role=alert]')).toBeVisible();
    await page.getByTestId('pdf-password-cancel').click();
    await expect(page.getByTestId('pdf-password-dialog')).toHaveCount(0);
  });

  test('saves edits to a user-password encrypted PDF and reopens them', async ({ page }) => {
    await openWithPassword(page, DATA + 'encrypted.pdf', 'secret');
    await page.waitForSelector('[data-field-name="name"]');
    await page.fill('[data-field-name="name"]', 'Encrypted Co');
    await page.getByTestId('pdf-tool-rect').click();
    const { P } = await pageBox(page);
    await drag(page, P(0.7, 0.4), P(0.85, 0.45));
    await expect.poll(() => authoredKinds(page)).toEqual(['rect']);
    const path = await saveDownload(page, 'encrypted.pdf');
    await openWithPassword(page, path, 'secret');
    await expect(page.locator('[data-field-name="name"]')).toHaveValue('Encrypted Co');
    await expect.poll(() => page.locator('[data-testid=pdf-annot-layer] g[data-kind=rect]').count()).toBe(1);
    expect(pageErrors(page)).toEqual([]);
  });

  test('saves a restrictions-only (owner password) PDF from the in-app Download button', async ({ page }) => {
    await openFile(page, DATA + 'owner-only.pdf');
    const rects = () => page.locator('[data-testid=pdf-annot-layer] g[data-kind=rect]').count();
    const before = await rects();
    await page.getByTestId('pdf-tool-rect').click();
    const { P } = await pageBox(page);
    await drag(page, P(0.7, 0.4), P(0.85, 0.45));
    await expect.poll(() => authoredKinds(page)).toEqual(['rect']);
    const [dl]: [Download, void] = await Promise.all([page.waitForEvent('download'), page.getByTestId('pdf-download').click()]);
    await openFile(page, (await dl.path())!);
    await expect.poll(rects).toBe(before + 1);
    expect(pageErrors(page)).toEqual([]);
  });

  test('a failing save is shown on screen and emits snx-error', async ({ page }) => {
    await openFile(page, DATA + 'owner-only.pdf');
    await captureErrors(page);
    await page.getByTestId('pdf-tool-rect').click();
    const { P } = await pageBox(page);
    await drag(page, P(0.3, 0.3), P(0.5, 0.4));
    await page.evaluate(() => window.snxHost.editor.session.setOriginal(new Uint8Array([1, 2, 3])));
    await page.getByTestId('pdf-download').click();
    await expect(page.locator('[data-testid=pdf-notice][role=alert]')).toBeVisible();
    await expect.poll(() => page.evaluate(() => (window as unknown as { __errs: string[] }).__errs.length)).toBe(1);
    expect(await page.evaluate(() => window.snxHost.editor.isDirty())).toBe(true);
    expect(pageErrors(page)).toEqual([]);
  });

  test('clicking away from a new text box only commits it', async ({ page }) => {
    await openFile(page, DATA + 'outline.pdf');
    await page.getByTestId('pdf-tool-freetext').click();
    const { P } = await pageBox(page);
    await page.mouse.click(...P(0.2, 0.2));
    await page.keyboard.type('Hello');
    await page.mouse.click(...P(0.6, 0.6));
    await expect.poll(() => authoredKinds(page)).toEqual(['freetext']);
    expect(await page.evaluate(() => window.snxHost.editor.session.undo.canUndo())).toBe(true);
    await page.evaluate(() => window.snxHost.editor.undo());
    expect(await authoredKinds(page)).toEqual([]);
  });

  test('existing annotations can be selected, moved and deleted right after opening; AP-less notes are visible', async ({ page }) => {
    await openFile(page, DATA + 'existing-annots.pdf');
    await expect.poll(() => page.locator('[data-testid=pdf-annot-layer] g[data-kind=rect]').count()).toBe(1);
    // The sticky note without /AP is drawn by the overlay (an icon path, not just a hit box).
    await expect.poll(() => page.locator('[data-testid=pdf-annot-layer] g[data-kind=note] path').count()).toBeGreaterThan(0);
    const hit = (await page.locator('[data-testid=pdf-annot-layer] g[data-kind=rect]').boundingBox())!;
    const c: [number, number] = [hit.x + hit.width / 2, hit.y + hit.height / 2];
    await drag(page, c, [c[0] + 60, c[1] + 40]);
    await expect.poll(() => page.evaluate(() => window.snxHost.editor.session.layer.selected)).not.toBeNull();
    await expect.poll(() => authoredKinds(page)).toEqual(['rect']);
    await page.keyboard.press('Delete');
    await expect.poll(() => page.locator('[data-testid=pdf-annot-layer] g[data-kind=rect]').count()).toBe(0);
  });

  test('highlights do not copy the page text into the comment', async ({ page }) => {
    await openFile(page, DATA + 'outline.pdf');
    await page.waitForSelector('[data-testid=pdf-page] .snx-pdf-text span');
    const span = page.locator('[data-testid=pdf-page] .snx-pdf-text span').first();
    const b = (await span.boundingBox())!;
    await drag(page, [b.x + 1, b.y + b.height / 2], [b.x + b.width - 1, b.y + b.height / 2]);
    await page.getByTestId('pdf-tool-highlight').click();
    await expect.poll(() => authoredKinds(page)).toEqual(['highlight']);
    expect(await page.evaluate(() => window.snxHost.editor.session.store.authored()[0].contents)).toBe('');
  });

  test('non-Latin free text is saved visibly (no "?"), without warnings', async ({ page }) => {
    await openFile(page, DATA + 'outline.pdf');
    await page.getByTestId('pdf-tool-freetext').click();
    const { P } = await pageBox(page);
    await page.mouse.click(...P(0.15, 0.4));
    await page.keyboard.type('Hello 上海 Привет');
    await page.keyboard.press('Escape');
    await expect.poll(() => authoredKinds(page)).toEqual(['freetext']);
    const path = await saveDownload(page, 'outline.pdf');
    await expect(page.locator('[data-testid=pdf-notice]')).toHaveCount(0);
    await openFile(page, path);
    const info = await page.evaluate(async () => {
      const doc = window.snxHost.editor.viewer.doc;
      const pg = await doc.getPage(1);
      const list = await pg.getAnnotations();
      const ft = list.find((a: { subtype: string }) => a.subtype === 'FreeText');
      const ops = await pg.getOperatorList({ annotationMode: 1 });
      return { contents: ft?.contentsObj?.str, hasAp: ft?.hasAppearance, images: ops.fnArray.filter((f: number) => f === 85 || f === 86 || f === 87).length };
    });
    expect(info.contents).toBe('Hello 上海 Привет');
    expect(info.hasAp).toBe(true);
    expect(info.images).toBeGreaterThan(0);
  });

  test('form fields on merged pages are fillable and saved', async ({ page }) => {
    await openFile(page, DATA + 'outline.pdf');
    const chooser = page.waitForEvent('filechooser');
    await page.getByTestId('pdf-merge').click();
    await (await chooser).setFiles(DATA + 'radio-form.pdf');
    await expect.poll(() => page.evaluate(() => window.snxHost.editor.viewer.pageCount)).toBe(11);
    await page.evaluate(() => window.snxHost.editor.goToPage(11));
    const field = page.locator('[data-field-name="name"][data-src]');
    await expect(field).toBeVisible();
    await field.fill('Merged Ltd');
    const path = await saveDownload(page, 'outline.pdf');
    await openFile(page, path);
    await page.evaluate(() => window.snxHost.editor.goToPage(11));
    await expect(page.locator('[data-field-name="name"]')).toHaveValue('Merged Ltd');
    expect(pageErrors(page)).toEqual([]);
  });

  test('pages can be reordered from the keyboard in the thumbnail rail', async ({ page }) => {
    await openFile(page, DATA + 'outline.pdf');
    await page.getByTestId('pdf-thumbs-toggle').click();
    await page.getByTestId('pdf-thumb-1').click();
    await page.keyboard.press('Alt+ArrowDown');
    await expect.poll(() => page.evaluate(() => (window.snxHost.editor.viewer.entries as { index: number }[]).map((e) => e.index).slice(0, 3))).toEqual([1, 0, 2]);
    await expect(page.getByTestId('pdf-thumb-2')).toBeFocused();
    await page.keyboard.press('Alt+ArrowDown');
    await expect.poll(() => page.evaluate(() => (window.snxHost.editor.viewer.entries as { index: number }[]).map((e) => e.index).slice(0, 3))).toEqual([1, 2, 0]);
    await page.keyboard.press('ArrowUp');
    await expect(page.getByTestId('pdf-thumb-2')).toBeFocused();
    await page.keyboard.press('Alt+Home');
    await expect.poll(() => page.evaluate(() => (window.snxHost.editor.viewer.entries as { index: number }[]).map((e) => e.index).slice(0, 3))).toEqual([2, 1, 0]);
    await page.keyboard.press('Control+z');
    await expect.poll(() => page.evaluate(() => (window.snxHost.editor.viewer.entries as { index: number }[]).map((e) => e.index).slice(0, 3))).toEqual([1, 2, 0]);
  });

  test('bookmarks to a deleted page do not break the saved file', async ({ page }) => {
    await openFile(page, DATA + 'outline.pdf');
    await page.getByTestId('pdf-thumbs-toggle').click();
    await page.getByTestId('pdf-thumb-5').click();
    await page.getByTestId('pdf-page-delete').click();
    await expect.poll(() => page.evaluate(() => window.snxHost.editor.viewer.pageCount)).toBe(9);
    const path = await saveDownload(page, 'outline.pdf');
    await openFile(page, path);
    await page.getByTestId('pdf-outline-toggle').click();
    const items = page.getByTestId('pdf-outline-item');
    await expect(items.first()).toBeVisible();
    for (const title of await items.allTextContents()) await items.filter({ hasText: title }).first().click();
    await page.getByTestId('pdf-outline-item').filter({ hasText: 'Last' }).click();
    await expect.poll(() => page.evaluate(() => window.snxHost.editor.stats().currentPage)).toBe(9);
    expect(pageErrors(page)).toEqual([]);
  });
});
