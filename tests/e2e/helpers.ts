import { expect, type Page, type Download } from '@playwright/test';

/* The demo exposes the <snx-office> element as window.snxHost; tests reach into editor internals. */
declare global {
  interface Window {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any -- tests poke at untyped editor internals
    snxHost: any;
    __snxT0?: number;
    __snxPainted?: number;
    __lat?: number[];
  }
}

export async function gotoDemo(page: Page): Promise<void> {
  const errors: string[] = [];
  page.on('pageerror', (e) => errors.push(e.message));
  await page.goto('/');
  await page.waitForSelector('[data-testid=fixture-select] option:nth-child(2)', { state: 'attached' });
  (page as Page & { __errors?: string[] }).__errors = errors;
}

export function pageErrors(page: Page): string[] {
  return (page as Page & { __errors?: string[] }).__errors ?? [];
}

/**
 * Selects a fixture and resolves with ms from the selection to the second animation frame after
 * `snx-ready` (i.e. the first frame that shows the document), including the fetch from the dev server.
 */
export async function openFixture(page: Page, name: string): Promise<number> {
  const value = await page.$eval(
    '[data-testid=fixture-select]',
    (sel, n) => [...(sel as HTMLSelectElement).options].find((o) => o.textContent === n)?.value ?? '',
    name
  );
  expect(value, `fixture ${name} listed`).not.toBe('');
  await page.evaluate(() => {
    window.__snxPainted = undefined;
    window.snxHost.addEventListener(
      'snx-ready',
      () => requestAnimationFrame(() => requestAnimationFrame(() => (window.__snxPainted = performance.now()))),
      { once: true }
    );
    window.__snxT0 = performance.now();
  });
  await page.selectOption('[data-testid=fixture-select]', value);
  await page.waitForFunction(() => window.__snxPainted !== undefined, undefined, { timeout: 30000 });
  return page.evaluate(() => window.__snxPainted! - window.__snxT0!);
}

/** Opens a local file through the demo's file input (used to reopen a saved download). */
export async function openFile(page: Page, path: string): Promise<void> {
  await page.evaluate(() => {
    window.__snxPainted = undefined;
    window.snxHost.addEventListener('snx-ready', () => requestAnimationFrame(() => (window.__snxPainted = performance.now())), { once: true });
  });
  await page.setInputFiles('[data-testid=file-input]', path);
  await page.waitForFunction(() => window.__snxPainted !== undefined, undefined, { timeout: 30000 });
}

/** Clicks the demo's save button and returns the downloaded file's local path. */
export async function saveDownload(page: Page, fileName: string): Promise<string> {
  const [dl]: [Download, void] = await Promise.all([page.waitForEvent('download'), page.click('[data-testid=save-btn]')]);
  expect(dl.suggestedFilename()).toBe(fileName);
  const path = await dl.path();
  expect(path).toBeTruthy();
  return path!;
}

export async function setMode(page: Page, mode: 'view' | 'edit'): Promise<void> {
  await page.selectOption('[data-testid=mode-select]', mode);
}

export function stats(xs: number[]): { median: number; p95: number; max: number; n: number } {
  const a = xs.slice().sort((x, y) => x - y);
  return { median: a[a.length >> 1], p95: a[Math.min(a.length - 1, Math.floor(a.length * 0.95))], max: a[a.length - 1], n: a.length };
}

/** Records keydown → (editor's input handler done + forced style/layout) per keystroke. */
export async function installLatencyProbe(page: Page, eventName: 'input' | 'beforeinput'): Promise<void> {
  await page.evaluate((ev) => {
    window.__lat = [];
    let t0 = 0;
    window.addEventListener('keydown', () => (t0 = performance.now()), true);
    // Bubble listener on window runs after the editor's own handler on the textarea.
    window.addEventListener(ev, () => {
      void document.body.offsetHeight;
      window.__lat!.push(performance.now() - t0);
    });
  }, eventName);
}

export function report(name: string, value: unknown): void {
  // Printed so `npx playwright test --reporter=line` shows the measured numbers.
  console.log(`[perf] ${name}: ${JSON.stringify(value)}`);
}
