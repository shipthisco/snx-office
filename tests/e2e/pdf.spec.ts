import { test, expect, type Page } from '@playwright/test';
import { gotoDemo, openFixture, openFile, saveDownload, setMode, pageErrors } from './helpers';

const annots = (page: Page) => page.$$eval('[data-testid=pdf-annot-layer] g[data-annot-id]', (g) => g.map((x) => (x as SVGGElement).dataset['kind']));

async function drag(page: Page, a: [number, number], b: [number, number]): Promise<void> {
  await page.mouse.move(...a);
  await page.mouse.down();
  await page.mouse.move(...b, { steps: 8 });
  await page.mouse.up();
}

test.describe('pdf', () => {
  test.beforeEach(async ({ page }) => {
    await page.setViewportSize({ width: 1400, height: 950 });
    await gotoDemo(page);
  });

  test('renders, annotates, fills a form, saves and reopens form.pdf', async ({ page }) => {
    await openFixture(page, 'form.pdf');
    await page.waitForSelector('[data-testid=pdf-page] canvas');
    await page.waitForSelector('[data-testid=pdf-field]');
    await expect(page.getByTestId('pdf-page').first()).toBeVisible();

    await page.fill('[data-field-name="shipper.name"]', 'E2E Shipping Co');
    const box = (await page.getByTestId('pdf-page').first().boundingBox())!;
    const P = (fx: number, fy: number): [number, number] => [box.x + fx * box.width, box.y + fy * box.height];
    await page.getByTestId('pdf-tool-rect').click();
    await drag(page, P(0.4, 0.3), P(0.55, 0.38));
    await expect.poll(() => annots(page)).toContain('rect');
    expect(await page.evaluate(() => window.snxHost.editor.isDirty())).toBe(true);

    const path = await saveDownload(page, 'form.pdf');
    await openFile(page, path);
    await page.waitForSelector('[data-testid=pdf-field]');
    await expect(page.locator('[data-field-name="shipper.name"]')).toHaveValue('E2E Shipping Co');
    await expect.poll(() => annots(page), { timeout: 10000 }).toContain('rect');
    expect(pageErrors(page)).toEqual([]);
  });

  test('view mode blocks edits', async ({ page }) => {
    await openFixture(page, 'form.pdf');
    await page.waitForSelector('[data-testid=pdf-field]');
    await setMode(page, 'view');
    await expect(page.getByTestId('pdf-edit-toolbar')).toBeHidden();
    await expect(page.locator('[data-field-name="shipper.name"]')).toBeDisabled();
    const n = (await annots(page)).length;
    const box = (await page.getByTestId('pdf-page').first().boundingBox())!;
    await drag(page, [box.x + box.width * 0.4, box.y + box.height * 0.3], [box.x + box.width * 0.55, box.y + box.height * 0.38]);
    expect((await annots(page)).length).toBe(n);
    expect(await page.evaluate(() => window.snxHost.editor.isDirty())).toBe(false);
  });

  test('bill-of-lading.pdf renders with selectable text', async ({ page }) => {
    await openFixture(page, 'bill-of-lading.pdf');
    await page.waitForSelector('[data-testid=pdf-page] canvas');
    await expect.poll(() => page.locator('[data-testid=pdf-page] .snx-pdf-text span').count()).toBeGreaterThan(5);
  });
});
