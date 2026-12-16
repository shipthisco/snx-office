import { test, expect, type Page } from '@playwright/test';
import { gotoDemo, openFixture, openFile, saveDownload, setMode, pageErrors } from './helpers';

/** Text runs (with bold flag) of every body paragraph, read from the model. */
async function runs(page: Page): Promise<{ text: string; b: boolean; i: boolean }[]> {
  return page.evaluate(() => {
    const out: { text: string; b: boolean; i: boolean }[] = [];
    type Node = { type: string; text?: string; props?: { b?: boolean; i?: boolean }; children?: Node[]; inlines?: Node[]; rows?: { cells: { blocks: Node[] }[] }[]; blocks?: Node[] };
    const inl = (l: Node[]) => {
      for (const x of l) {
        if (x.type === 'text') out.push({ text: x.text!, b: !!x.props?.b, i: !!x.props?.i });
        else if (x.children) inl(x.children);
      }
    };
    const walk = (bs: Node[]) => {
      for (const b of bs) {
        if (b.type === 'p') inl(b.inlines!);
        else if (b.type === 'tbl') for (const r of b.rows!) for (const c of r.cells) walk(c.blocks);
        else if (b.blocks) walk(b.blocks);
      }
    };
    walk(window.snxHost.editor.doc.body.blocks);
    return out;
  });
}

async function clickEndOfLine(page: Page, text: string): Promise<void> {
  const line = page.locator('[data-testid=docx-page] .snx-docx-line', { hasText: text }).first();
  const box = (await line.boundingBox())!;
  await page.mouse.click(box.x + box.width - 2, box.y + box.height / 2);
}

test.describe('docx', () => {
  test.beforeEach(async ({ page }) => {
    await page.setViewportSize({ width: 1400, height: 950 });
    await gotoDemo(page);
  });

  test('renders, edits, saves and reopens invoice.docx', async ({ page }) => {
    await openFixture(page, 'invoice.docx');
    const first = page.locator('[data-testid=docx-page][data-page="0"]');
    await expect(first).toContainText('Acme Logistics');
    await expect(first.locator('img')).toHaveCount(1);
    await expect(page.getByTestId('docx-status-page')).toContainText(/of/);

    await clickEndOfLine(page, 'Invoice number');
    await page.keyboard.press('End');
    await page.keyboard.type(' E2EMARK');
    await expect(first).toContainText('E2EMARK');
    // Select the typed word and make it italic from the toolbar.
    for (let i = 0; i < 'E2EMARK'.length; i++) await page.keyboard.press('Shift+ArrowLeft');
    await page.getByTestId('docx-tb-italic').click();
    expect((await runs(page)).some((r) => r.text.includes('E2EMARK') && r.i)).toBe(true);
    // Undo removes the italic, redo restores it.
    await page.keyboard.press('ControlOrMeta+z');
    expect((await runs(page)).some((r) => r.text.includes('E2EMARK') && r.i)).toBe(false);
    await page.keyboard.press('ControlOrMeta+Shift+z');
    expect((await runs(page)).some((r) => r.text.includes('E2EMARK') && r.i)).toBe(true);

    const path = await saveDownload(page, 'invoice.docx');
    await openFile(page, path);
    await expect(page.locator('[data-testid=docx-page][data-page="0"]')).toContainText('E2EMARK');
    const after = await runs(page);
    expect(after.some((r) => r.text.includes('E2EMARK') && r.i)).toBe(true);
    expect(after.some((r) => r.text.includes('Payment'))).toBe(true);
    expect(pageErrors(page)).toEqual([]);
  });

  test('view mode blocks edits', async ({ page }) => {
    await openFixture(page, 'invoice.docx');
    await setMode(page, 'view');
    const before = JSON.stringify(await runs(page));
    await clickEndOfLine(page, 'Invoice number');
    await page.keyboard.type('SHOULDNOTAPPEAR');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Backspace');
    expect(JSON.stringify(await runs(page))).toBe(before);
    expect(await page.evaluate(() => window.snxHost.editor.isDirty())).toBe(false);
    await expect(page.getByTestId('docx-tb-bold')).toBeHidden();
  });
});
