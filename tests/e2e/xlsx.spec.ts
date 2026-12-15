import { test, expect, type Page } from '@playwright/test';
import { gotoDemo, openFixture, openFile, saveDownload, setMode, pageErrors } from './helpers';

async function cellXY(page: Page, r: number, c: number): Promise<{ x: number; y: number }> {
  return page.evaluate(
    ([r, c]) => {
      const v = window.snxHost.editor.view;
      const rc = v.cellRect(r, c);
      const b = v.el.getBoundingClientRect();
      return { x: b.left + rc.x + rc.w / 2, y: b.top + rc.y + rc.h / 2 };
    },
    [r, c]
  );
}
const value = (page: Page, r: number, c: number) => page.evaluate(([r, c]) => window.snxHost.editor.view.sheet.getValue(r, c), [r, c]);
const formula = (page: Page, r: number, c: number) => page.evaluate(([r, c]) => window.snxHost.editor.view.sheet.getFormula(r, c), [r, c]);

test.describe('xlsx', () => {
  test.beforeEach(async ({ page }) => {
    await page.setViewportSize({ width: 1400, height: 850 });
    await gotoDemo(page);
  });

  test('renders, edits, saves and reopens shipments.xlsx', async ({ page }) => {
    await openFixture(page, 'shipments.xlsx');
    await expect(page.getByTestId('xlsx-grid')).toBeVisible();
    await expect(page.getByTestId('xlsx-sheet-tab')).toHaveCount(2);
    // The canvas has painted something other than white.
    const painted = await page.evaluate(() => {
      const c = document.querySelector('[data-testid=xlsx-canvas]') as HTMLCanvasElement;
      const d = c.getContext('2d')!.getImageData(0, 0, Math.min(400, c.width), Math.min(200, c.height)).data;
      let n = 0;
      for (let i = 0; i < d.length; i += 4) if (d[i] < 200 || d[i + 1] < 200 || d[i + 2] < 200) n++;
      return n;
    });
    expect(painted).toBeGreaterThan(100);
    // Formula computed on load (G2 = E2*F2).
    expect(await formula(page, 1, 6)).toBe('E2*F2');
    expect(typeof (await value(page, 1, 6))).toBe('number');

    // Core edit: type a value and a formula into empty column M.
    let p = await cellXY(page, 1, 12);
    await page.mouse.click(p.x, p.y);
    await expect(page.getByTestId('xlsx-namebox')).toHaveValue('M2');
    await page.keyboard.type('123');
    await page.keyboard.press('Enter');
    await page.keyboard.type('=M2*2');
    await page.keyboard.press('Enter');
    expect(await value(page, 1, 12)).toBe(123);
    expect(await value(page, 2, 12)).toBe(246);
    // Bold via toolbar on M2.
    p = await cellXY(page, 1, 12);
    await page.mouse.click(p.x, p.y);
    await page.getByTestId('xlsx-tb-bold').click();
    // Undo/redo round trip on the bold.
    await page.keyboard.press('ControlOrMeta+z');
    await page.keyboard.press('ControlOrMeta+y');

    const path = await saveDownload(page, 'shipments.xlsx');
    await openFile(page, path);
    await page.waitForFunction(() => window.snxHost.editor?.view?.sheet);
    expect(await value(page, 1, 12)).toBe(123);
    expect(await formula(page, 2, 12)).toBe('M2*2');
    expect(await value(page, 2, 12)).toBe(246);
    const bold = await page.evaluate(() => {
      const e = window.snxHost.editor;
      const s = e.view.sheet;
      return e.wb.styles.resolve(s.getStyle(1, 12)).font.b;
    });
    expect(bold).toBe(true);
    expect(pageErrors(page)).toEqual([]);
  });

  test('view mode blocks edits', async ({ page }) => {
    await openFixture(page, 'shipments.xlsx');
    await setMode(page, 'view');
    const before = await value(page, 1, 1);
    const p = await cellXY(page, 1, 1);
    await page.mouse.dblclick(p.x, p.y);
    await page.keyboard.type('XYZ');
    await page.keyboard.press('Enter');
    await page.keyboard.press('Delete');
    expect(await value(page, 1, 1)).toBe(before);
    expect(await page.evaluate(() => window.snxHost.editor.isDirty())).toBe(false);
    await expect(page.getByTestId('xlsx-tb-bold')).toBeHidden();
  });
});
