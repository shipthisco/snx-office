/**
 * Performance budgets from docs/superpowers/specs/2026-12-15-snx-office-design.md, measured in Chromium
 * against the demo. Times include fetching the fixture from the dev server. Numbers are printed with
 * a [perf] prefix.
 */
import { test, expect, type Page } from '@playwright/test';
import { gotoDemo, openFixture, installLatencyProbe, stats, report } from './helpers';

/** Scrolls `selector` by `dy` px per animation frame for `frames` frames; returns frame intervals (ms). */
async function scrollFrames(page: Page, selector: string, dy: number, frames: number): Promise<number[]> {
  return page.evaluate(
    ([sel, dy, frames]) =>
      new Promise<number[]>((resolve) => {
        const el = document.querySelector(sel as string) as HTMLElement;
        const out: number[] = [];
        let last = performance.now();
        let i = 0;
        const step = (t: number) => {
          out.push(t - last);
          last = t;
          el.scrollTop += dy as number;
          if (++i < (frames as number)) requestAnimationFrame(step);
          else resolve(out.slice(2));
        };
        requestAnimationFrame((t) => {
          last = t;
          requestAnimationFrame(step);
        });
      }),
    [selector, dy, frames] as const
  );
}

test.describe('performance budgets', () => {
  test.beforeEach(async ({ page }) => {
    await page.setViewportSize({ width: 1400, height: 850 });
    await gotoDemo(page);
  });

  test('big.xlsx (100k x 10) first paint < 3 s, scroll p95 < 25 ms', async ({ page }) => {
    const ms = await openFixture(page, 'big.xlsx');
    report('big.xlsx first paint ms', Math.round(ms));
    expect(ms).toBeLessThan(3000);
    const frames = await scrollFrames(page, '[data-testid=xlsx-grid]', 60, 300);
    const s = stats(frames);
    report('big.xlsx scroll frame interval ms', s);
    // 60 fps = 16.7 ms; allow headless jitter but catch real jank.
    expect(s.p95).toBeLessThan(25);
    expect(await page.evaluate(() => (document.querySelector('[data-testid=xlsx-grid]') as HTMLElement).scrollTop)).toBeGreaterThan(10000);
  });

  test('big.pdf (300 pages) first page < 1 s, scroll p95 < 25 ms', async ({ page }) => {
    await page.evaluate(() => {
      window.__snxT0 = performance.now();
      const mo = new MutationObserver(() => {
        const c = document.querySelector('[data-testid=pdf-page] canvas') as HTMLCanvasElement | null;
        if (c && c.width > 0 && window.__snxPainted === undefined) {
          window.__snxPainted = performance.now();
          mo.disconnect();
        }
      });
      mo.observe(document.body, { childList: true, subtree: true, attributes: true });
    });
    const value = await page.$eval('[data-testid=fixture-select]', (s) => [...(s as HTMLSelectElement).options].find((o) => o.textContent === 'big.pdf')!.value);
    const t0 = await page.evaluate(() => (window.__snxT0 = performance.now()));
    await page.selectOption('[data-testid=fixture-select]', value);
    await page.waitForFunction(() => window.__snxPainted !== undefined, undefined, { timeout: 20000 });
    const ms = (await page.evaluate(() => window.__snxPainted!)) - t0;
    report('big.pdf first page canvas ms', Math.round(ms));
    expect(ms).toBeLessThan(1000);
    expect(await page.getByTestId('pdf-page').count()).toBe(300);
    await page.waitForTimeout(500);
    const s = stats(await scrollFrames(page, '[data-testid=pdf-scroll]', 80, 300));
    report('big.pdf scroll frame interval ms', s);
    expect(s.p95).toBeLessThan(25);
    const live = await page.evaluate(() => window.snxHost.editor.stats());
    report('big.pdf canvases after scroll', live);
    expect(live.liveCanvases).toBeLessThanOrEqual(16);
  });

  test('invoice.docx first page < 1 s', async ({ page }) => {
    const ms = await openFixture(page, 'invoice.docx');
    report('invoice.docx first paint ms', Math.round(ms));
    await expect(page.locator('[data-testid=docx-page][data-page="0"] .snx-docx-line').first()).toBeVisible();
    expect(ms).toBeLessThan(1000);
  });

  test('docx typing: keystroke handling + layout < 16 ms', async ({ page }) => {
    await openFixture(page, 'invoice.docx');
    const line = page.locator('[data-testid=docx-page] .snx-docx-line', { hasText: 'Invoice number' }).first();
    const box = (await line.boundingBox())!;
    await page.mouse.click(box.x + box.width - 2, box.y + box.height / 2);
    await installLatencyProbe(page, 'beforeinput');
    await page.keyboard.type(' the quick brown fox jumps over the lazy dog', { delay: 20 });
    const s = stats(await page.evaluate(() => window.__lat!));
    report('docx keystroke ms', s);
    expect(s.n).toBeGreaterThan(30);
    expect(s.p95).toBeLessThan(16);
  });

  test('xlsx in-cell typing on big.xlsx: keystroke handling + layout < 16 ms', async ({ page }) => {
    await openFixture(page, 'big.xlsx');
    const p = await page.evaluate(() => {
      const v = window.snxHost.editor.view;
      const rc = v.cellRect(3, 2);
      const b = v.el.getBoundingClientRect();
      return { x: b.left + rc.x + rc.w / 2, y: b.top + rc.y + rc.h / 2 };
    });
    await page.mouse.click(p.x, p.y);
    await page.keyboard.type('x');
    await page.waitForSelector('[data-testid=xlsx-cell-editor]');
    await installLatencyProbe(page, 'input');
    await page.keyboard.type('the quick brown fox jumps over the lazy dog', { delay: 20 });
    const s = stats(await page.evaluate(() => window.__lat!));
    report('xlsx keystroke ms', s);
    expect(s.n).toBeGreaterThan(30);
    expect(s.p95).toBeLessThan(16);
    // Commit (Enter): keydown → next painted frame.
    await page.evaluate(() => {
      window.addEventListener(
        'keydown',
        () => {
          const t0 = performance.now();
          requestAnimationFrame(() => (window.__snxPainted = performance.now() - t0));
        },
        { capture: true, once: true }
      );
      window.__snxPainted = undefined;
    });
    await page.keyboard.press('Enter');
    await page.waitForFunction(() => window.__snxPainted !== undefined);
    const commit = await page.evaluate(() => window.__snxPainted!);
    report('xlsx commit cell to next frame ms', Math.round(commit * 10) / 10);
    expect(commit).toBeLessThan(50);
    expect(await page.evaluate(() => window.snxHost.editor.view.sheet.getValue(3, 2))).toBe('xthe quick brown fox jumps over the lazy dog');
  });
});
