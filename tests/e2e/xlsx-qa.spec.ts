/**
 * Regression tests for xlsx QA findings: formula performance with shared big ranges, keyboard, point mode
 * across sheets, find & replace, CSV download, sheet delete confirmation, rich text editing, wheel zoom.
 */
import { test, expect, type Page } from '@playwright/test';
import { zipSync, strToU8 } from 'fflate';
import { gotoDemo, openFixture, pageErrors, report } from './helpers';

/** A minimal .xlsx with one sheet "S": A = 1..n, B = A_i / SUM($A$1:$A$n), C = SUM($A$1:A_i). No cached values. */
function bigFormulaBook(n: number): Uint8Array {
  let rows = '';
  for (let i = 1; i <= n; i++)
    rows += `<row r="${i}"><c r="A${i}"><v>${i}</v></c><c r="B${i}"><f>A${i}/SUM($A$1:$A$${n})</f></c><c r="C${i}"><f>SUM($A$1:A${i})</f></c></row>`;
  const files = {
    '[Content_Types].xml': strToU8('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'),
    '_rels/.rels': strToU8('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'),
    'xl/workbook.xml': strToU8('<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'),
    'xl/_rels/workbook.xml.rels': strToU8('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'),
    'xl/worksheets/sheet1.xml': strToU8(`<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`),
  };
  return zipSync(files);
}

/** Open bytes through the demo's file input (built in the page, no temp file needed). */
async function openBytes(page: Page, name: string, bytes: Uint8Array): Promise<void> {
  await page.evaluate(
    ([name, data]) => {
      window.__snxPainted = undefined;
      window.snxHost.addEventListener('snx-ready', () => requestAnimationFrame(() => (window.__snxPainted = performance.now())), { once: true });
      const input = document.querySelector('[data-testid=file-input]') as HTMLInputElement;
      const dt = new DataTransfer();
      dt.items.add(new File([new Uint8Array(data as number[])], name as string));
      input.files = dt.files;
      input.dispatchEvent(new Event('change', { bubbles: true }));
    },
    [name, Array.from(bytes)] as const
  );
  await page.waitForFunction(() => window.__snxPainted !== undefined, undefined, { timeout: 30000 });
}

async function cellXY(page: Page, r: number, c: number): Promise<{ x: number; y: number }> {
  return page.evaluate(
    ([r, c]) => {
      const v = window.snxHost.editor.view;
      v.scrollToCell(r, c);
      v.renderNow();
      const rc = v.cellRect(r, c);
      const b = v.el.getBoundingClientRect();
      return { x: b.left + rc.x + rc.w / 2, y: b.top + rc.y + rc.h / 2 };
    },
    [r, c]
  );
}
async function click(page: Page, r: number, c: number): Promise<void> {
  const p = await cellXY(page, r, c);
  await page.mouse.click(p.x, p.y);
}
const value = (page: Page, r: number, c: number) => page.evaluate(([r, c]) => window.snxHost.editor.view.sheet.getValue(r, c), [r, c]);
const formula = (page: Page, r: number, c: number) => page.evaluate(([r, c]) => window.snxHost.editor.view.sheet.getFormula(r, c), [r, c]);
/** ms until the main thread runs a task after `fn` (i.e. how long the page was blocked). */
async function blockedFor(page: Page): Promise<number> {
  return page.evaluate(() => new Promise<number>((res) => {
    const t = performance.now();
    setTimeout(() => requestAnimationFrame(() => res(performance.now() - t)), 0);
  }));
}

test.describe('xlsx QA regressions', () => {
  test.beforeEach(async ({ page }) => {
    await page.setViewportSize({ width: 1400, height: 850 });
    await gotoDemo(page);
  });

  test('20k rows of %-of-total and running sums: calc and edits stay fast', async ({ page }) => {
    const n = 20000;
    const bytes = bigFormulaBook(n);
    // open + the post-load calculation (the file has no cached values) must not freeze the tab
    const t0 = Date.now();
    await openBytes(page, `shared-ranges-${n}.xlsx`, bytes);
    await page.waitForFunction(() => typeof window.snxHost.editor.view.sheet.getValue(9, 1) === 'number', undefined, { timeout: 10000 });
    const calcMs = Date.now() - t0;
    const total = (n * (n + 1)) / 2;
    expect(await value(page, 9, 1)).toBeCloseTo(10 / total, 12);
    expect(await value(page, n - 1, 2)).toBe(total);
    await click(page, 2, 0);
    const t1 = await page.evaluate(() => performance.now());
    await page.keyboard.type('999');
    await page.keyboard.press('Enter');
    const editMs = (await page.evaluate(() => new Promise<number>((r) => requestAnimationFrame(() => r(performance.now()))))) - t1;
    const total2 = total - 3 + 999;
    expect(await value(page, 9, 1)).toBeCloseTo(10 / total2, 12);
    expect(await value(page, n - 1, 2)).toBe(total2);
    report('xlsx shared ranges 20k', { calcMs, editMs });
    expect(calcMs).toBeLessThan(3000);
    expect(editMs).toBeLessThan(1000);
    expect(await blockedFor(page)).toBeLessThan(500);
    expect(pageErrors(page)).toEqual([]);
  });

  test('Shift+Space selects the row instead of typing a space', async ({ page }) => {
    await openFixture(page, 'shipments.xlsx');
    const before = await value(page, 5, 1);
    await click(page, 5, 1);
    await page.keyboard.press('Shift+Space');
    await page.keyboard.press('Enter');
    expect(await value(page, 5, 1)).toBe(before);
    const sel = await page.evaluate(() => window.snxHost.editor.view.selection.ranges[0]);
    expect(sel.r1).toBe(5);
    expect(sel.c1).toBe(0);
    expect(sel.c2).toBeGreaterThan(1000);
  });

  test('clicking another sheet while typing a formula inserts a Sheet!A1 reference', async ({ page }) => {
    await openFixture(page, 'shipments.xlsx');
    await click(page, 40, 12);
    await page.keyboard.type('=');
    await page.getByTestId('xlsx-sheet-tab').nth(1).click();
    const other = await page.evaluate(() => window.snxHost.editor.view.sheet.name);
    await click(page, 1, 1);
    await expect(page.getByTestId('xlsx-formula-input')).toHaveValue(new RegExp(`^=('?${other}'?)!B2$`));
    await page.keyboard.press('Enter');
    const back = await page.evaluate(() => window.snxHost.editor.view.sheet.name);
    expect(back).not.toBe(other);
    expect(await formula(page, 40, 12)).toMatch(/!B2$/);
    const expected = await page.evaluate((o) => window.snxHost.editor.wb.getSheet(o).getValue(1, 1), other);
    expect(await value(page, 40, 12)).toBe(expected);
  });

  test('find & replace toolbar button shows the replace row', async ({ page }) => {
    await openFixture(page, 'shipments.xlsx');
    await page.getByTestId('xlsx-tb-find').click();
    await expect(page.getByTestId('xlsx-replace-input')).toBeVisible();
    await page.getByTestId('xlsx-find-close').click();
    await click(page, 1, 1);
    await page.keyboard.press('ControlOrMeta+f');
    await expect(page.getByTestId('xlsx-replace-input')).toBeHidden();
    await page.getByTestId('xlsx-find-show-replace').click();
    await expect(page.getByTestId('xlsx-replace-input')).toBeVisible();
  });

  test('CSV download button and sheet delete confirmation', async ({ page }) => {
    await openFixture(page, 'shipments.xlsx');
    const [dl] = await Promise.all([page.waitForEvent('download'), page.getByTestId('xlsx-tb-csv').click()]);
    expect(dl.suggestedFilename()).toMatch(/\.csv$/);
    const sheets = await page.getByTestId('xlsx-sheet-tab').count();
    await page.getByTestId('xlsx-sheet-tab').nth(0).click({ button: 'right' });
    await page.getByTestId('xlsx-tab-menu-delete').click();
    await expect(page.getByTestId('xlsx-confirm-delete-sheet')).toBeVisible();
    await page.getByTestId('xlsx-confirm-delete-sheet-cancel').click();
    await expect(page.getByTestId('xlsx-sheet-tab')).toHaveCount(sheets);
    await page.getByTestId('xlsx-sheet-tab').nth(0).click({ button: 'right' });
    await page.getByTestId('xlsx-tab-menu-delete').click();
    await page.getByTestId('xlsx-confirm-delete-sheet-ok').click();
    await expect(page.getByTestId('xlsx-sheet-tab')).toHaveCount(sheets - 1);
  });

  test('editing a rich text cell keeps its runs; one wheel notch zooms ~10%', async ({ page }) => {
    await openFixture(page, 'shipments.xlsx');
    await page.evaluate(() => {
      const e = window.snxHost.editor;
      e.view.sheet.setRichText(30, 12, [{ text: 'plain ' }, { text: 'bold', font: { b: true } }]);
      e.view.invalidateLayout();
    });
    await click(page, 30, 12);
    await page.keyboard.press('F2');
    await page.keyboard.type('!');
    await page.keyboard.press('Enter');
    const runs = await page.evaluate(() => window.snxHost.editor.view.sheet.getRich(30, 12));
    expect(runs).toEqual([{ text: 'plain ' }, { text: 'bold!', font: { b: true } }]);
    const p = await cellXY(page, 5, 5);
    await page.mouse.move(p.x, p.y);
    const z0 = await page.evaluate(() => window.snxHost.editor.view.zoom);
    await page.keyboard.down('Control');
    await page.mouse.wheel(0, -100);
    await page.keyboard.up('Control');
    await page.waitForTimeout(100);
    const z1 = await page.evaluate(() => window.snxHost.editor.view.zoom);
    expect(z1 / z0).toBeGreaterThan(1.05);
    expect(z1 / z0).toBeLessThan(1.2);
  });
});
