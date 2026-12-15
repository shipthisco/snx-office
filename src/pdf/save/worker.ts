/** Save worker: builds the PDF off the main thread so large files never freeze the UI. */
import { buildPdf, type SaveInput } from './write';

const scope = self as unknown as {
  onmessage: ((e: MessageEvent<SaveInput>) => void) | null;
  postMessage(msg: unknown, transfer?: Transferable[]): void;
};

scope.onmessage = async (e) => {
  try {
    const r = await buildPdf(e.data);
    scope.postMessage({ ok: true, result: r }, [r.bytes.buffer]);
  } catch (err) {
    scope.postMessage({ ok: false, message: err instanceof Error ? err.message : String(err) });
  }
};
