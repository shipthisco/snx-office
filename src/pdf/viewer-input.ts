/**
 * Viewer helpers split out of viewer.ts: Ctrl/pinch zoom, hand-tool panning, destination
 * resolution, and the high-zoom "detail" overlay scheduling.
 */
import { normRotation, outputScale, visibleRange, PDF_TO_CSS } from './geometry';
import type { DrawParams, PageView } from './page-view';
import type { PDFDocumentProxy } from './pdfjs';
import type { Viewer } from './viewer';

/**
 * At high zoom the main canvas is capped below devicePixelRatio; once scrolling pauses, render the
 * visible part of such pages at full resolution into a small overlay canvas.
 */
export function updateDetail(v: Viewer, views: PageView[], live: Set<number>, params: DrawParams, maxVisible: number): void {
  const L = v.layout;
  const st = v.scrollEl;
  const top = st.scrollTop;
  const bottom = top + st.clientHeight;
  const left = st.scrollLeft;
  const right = left + st.clientWidth;
  const [a, b0] = visibleRange(L, top, bottom);
  const b = Math.min(b0, a + maxVisible - 1);
  for (const i of live) if (i < a || i > b) views[i].dropDetail();
  const M = 96;
  for (let i = a; i <= b; i++) {
    const pv = views[i];
    const os = outputScale(L.w[i], L.h[i], params.dpr, params.maxPixels);
    if (os >= params.dpr - 0.01 || !pv.hasCanvas()) {
      pv.dropDetail();
      continue;
    }
    const x0 = Math.max(0, Math.floor(left - L.x[i] - M));
    const y0 = Math.max(0, Math.floor(top - L.y[i] - M));
    const x1 = Math.min(L.w[i], Math.ceil(right - L.x[i] + M));
    const y1 = Math.min(L.h[i], Math.ceil(bottom - L.y[i] + M));
    if (x1 <= x0 || y1 <= y0) continue;
    const rect = { x: x0, y: y0, w: x1 - x0, h: y1 - y0 };
    void v
      .getPage(i)
      .then((pg) => (live.has(i) ? pv.drawDetail(pg, params, L.w[i], L.h[i], rect) : undefined))
      .catch((e) => console.warn('[snx-pdf] detail render failed', e));
  }
}

export function installInput(v: Viewer): void {
  const st = v.scrollEl;
  st.addEventListener(
    'wheel',
    (e: WheelEvent) => {
      if (!(e.ctrlKey || e.metaKey) || !v.doc) return;
      e.preventDefault();
      const dy = e.deltaMode === 1 ? e.deltaY * 16 : e.deltaY;
      const factor = Math.exp(-Math.max(-300, Math.min(300, dy)) * 0.0015);
      v.setZoom(v.zoom * factor, 'custom', e.clientX, e.clientY);
    },
    { passive: false }
  );
  st.addEventListener('pointerdown', (e: PointerEvent) => {
    if (!v.handTool || e.button !== 0) return;
    const t = e.target as HTMLElement;
    if (t.closest('a')) return;
    e.preventDefault();
    const sx = e.clientX + st.scrollLeft;
    const sy = e.clientY + st.scrollTop;
    st.classList.add('snx-pdf-grabbing');
    const move = (m: PointerEvent) => {
      st.scrollLeft = sx - m.clientX;
      st.scrollTop = sy - m.clientY;
    };
    const up = () => {
      st.classList.remove('snx-pdf-grabbing');
      window.removeEventListener('pointermove', move);
      window.removeEventListener('pointerup', up);
    };
    window.addEventListener('pointermove', move);
    window.addEventListener('pointerup', up);
  });
}

/** Resolve a named or explicit destination of the opened file and scroll to it. */
export async function goToDest(v: Viewer, dest: string | unknown[] | null | undefined): Promise<void> {
  const doc = v.doc;
  if (!doc || dest == null) return;
  let explicit: unknown[] | null;
  let index: number;
  try {
    // Broken files (or files saved by tools that removed pages) can point at missing names or pages:
    // such links simply go nowhere instead of throwing.
    explicit = typeof dest === 'string' ? await doc.getDestination(dest) : dest;
    if (!Array.isArray(explicit) || !explicit.length) return;
    const ref = explicit[0];
    if (typeof ref === 'number') index = ref;
    else if (ref && typeof ref === 'object') index = await doc.getPageIndex(ref as Parameters<PDFDocumentProxy['getPageIndex']>[0]);
    else return;
  } catch {
    return;
  }
  index = v.displayIndexOf(0, index);
  if (index < 0) return;
  const kind = (explicit[1] as { name?: string } | undefined)?.name;
  const args = explicit.slice(2) as (number | null)[];
  let x: number | null = null;
  let y: number | null = null;
  if (kind === 'XYZ') [x, y] = [args[0] ?? null, args[1] ?? null];
  else if (kind === 'FitH' || kind === 'FitBH') y = args[0] ?? null;
  else if (kind === 'FitR') [x, y] = [args[0] ?? null, args[3] ?? null];
  if (y == null && x == null) return v.goToPage(index);
  const page = await v.getPage(index);
  const vp = page.getViewport({ scale: v.zoom * PDF_TO_CSS, rotation: normRotation(page.rotate + v.entries[index].rotate + v.rotation) });
  const [vx, vy] = vp.convertToViewportPoint(x ?? page.view[0], y ?? page.view[3]);
  v.goToPage(index, Math.max(0, vy), x != null ? vx : null);
}
