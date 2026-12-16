/**
 * Runs the save in a dedicated module worker (pdf-lib parsing and writing of a 300-page file takes
 * hundreds of ms). Falls back to the main thread where workers are unavailable (tests, old hosts).
 * pdf-lib is only ever loaded here, on first save, so it never weighs on first paint.
 */
import type { SaveInput, SaveResult } from './write';
import { getAssetBaseUrl } from '../../core/assets';

interface Reply {
  ok: boolean;
  result?: SaveResult;
  message?: string;
}

/** A save that ran and failed (as opposed to a worker that could not start). */
export class SaveError extends Error {}

export async function runSave(input: SaveInput): Promise<SaveResult> {
  if (typeof Worker !== 'undefined') {
    let worker: Worker | null = null;
    try {
      // Hosts that relocate assets get the worker from their asset base; the literal pattern below is what
      // the bundler needs to emit the worker chunk, so it stays as written.
      const base = getAssetBaseUrl();
      worker = base
        ? new Worker(base + 'pdf-save-worker.js', { type: 'module' })
        : new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' });
    } catch {
      worker = null;
    }
    if (worker) {
      const w = worker;
      try {
        const reply = await new Promise<Reply>((resolve, reject) => {
          w.onmessage = (e: MessageEvent<Reply>) => resolve(e.data);
          w.onerror = (e) => reject(new Error(e.message || 'Save worker failed'));
          w.postMessage(input);
        });
        if (!reply.ok || !reply.result) throw new SaveError(reply.message ?? 'Save failed');
        return reply.result;
      } catch (e) {
        // A worker that cannot start (CSP, bundler) is retried on the main thread; real save errors are rethrown.
        if (e instanceof SaveError || !(e instanceof Error) || !/worker/i.test(e.message)) throw e;
      } finally {
        w.terminate();
      }
    }
  }
  const { buildPdf } = await import('./write');
  return buildPdf(input);
}
