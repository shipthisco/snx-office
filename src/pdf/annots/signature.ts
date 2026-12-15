/**
 * Signature pad: the user draws a signature once per session; it is kept as normalised strokes and
 * placed on pages as an Ink annotation (vector, so it stays sharp and saves as a real annotation).
 */
import { h } from '../../core/dom';

/** Strokes as flat [u, v, …] with u in [0, 1] across the width and v = y / width (y down). */
export interface Signature {
  strokes: number[][];
  /** height / width of the drawn bounds. */
  aspect: number;
}

/** Normalise raw canvas strokes (px, y down) to a unit-width box around their bounds. */
export function normalizeSignature(strokes: number[][]): Signature | null {
  let l = Infinity,
    t = Infinity,
    r = -Infinity,
    b = -Infinity;
  for (const s of strokes)
    for (let i = 0; i + 1 < s.length; i += 2) {
      l = Math.min(l, s[i]);
      r = Math.max(r, s[i]);
      t = Math.min(t, s[i + 1]);
      b = Math.max(b, s[i + 1]);
    }
  if (!Number.isFinite(l)) return null;
  const w = Math.max(1, r - l);
  return { strokes: strokes.map((s) => s.map((v, i) => (i % 2 ? (v - t) / w : (v - l) / w))), aspect: Math.max(0.05, (b - t) / w) };
}

/** Place a signature centred on (x, y) in PDF space with the given width. Returns ink paths. */
export function placeSignature(sig: Signature, x: number, y: number, width: number): number[][] {
  const h = width * sig.aspect;
  const x0 = x - width / 2;
  const y0 = y + h / 2;
  return sig.strokes.map((s) => s.map((v, i) => (i % 2 ? y0 - v * width : x0 + v * width)));
}

export function drawSignature(host: HTMLElement, t: (s: string) => string): Promise<Signature | null> {
  return new Promise((resolve) => {
    const W = 460;
    const H = 180;
    const canvas = h('canvas', { class: 'snx-pdf-sig-canvas', 'data-testid': 'pdf-signature-pad', width: W, height: H });
    const ctx = canvas.getContext('2d');
    const strokes: number[][] = [];
    let cur: number[] | null = null;
    const pos = (e: PointerEvent) => {
      const r = canvas.getBoundingClientRect();
      return [((e.clientX - r.left) * W) / r.width, ((e.clientY - r.top) * H) / r.height];
    };
    const redraw = () => {
      if (!ctx) return;
      ctx.clearRect(0, 0, W, H);
      ctx.lineWidth = 2.5;
      ctx.lineCap = ctx.lineJoin = 'round';
      ctx.strokeStyle = '#111827';
      for (const s of strokes) {
        ctx.beginPath();
        ctx.moveTo(s[0], s[1]);
        for (let i = 2; i + 1 < s.length; i += 2) ctx.lineTo(s[i], s[i + 1]);
        if (s.length === 2) ctx.lineTo(s[0] + 0.1, s[1]);
        ctx.stroke();
      }
    };
    canvas.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      canvas.setPointerCapture?.(e.pointerId);
      cur = pos(e);
      strokes.push(cur);
      redraw();
    });
    canvas.addEventListener('pointermove', (e) => {
      if (!cur) return;
      for (const ev of e.getCoalescedEvents?.() ?? [e]) cur.push(...pos(ev));
      redraw();
    });
    const end = () => (cur = null);
    canvas.addEventListener('pointerup', end);
    canvas.addEventListener('pointercancel', end);
    const finish = (v: Signature | null) => {
      modal.remove();
      resolve(v);
    };
    const modal = h(
      'div',
      { class: 'snx-pdf-modal', 'data-testid': 'pdf-signature-dialog' },
      h(
        'div',
        { class: 'snx-dialog', role: 'dialog', 'aria-label': t('Draw your signature') },
        h('h3', { class: 'snx-pdf-dialog-title' }, t('Draw your signature')),
        canvas,
        h(
          'div',
          { class: 'snx-pdf-dialog-buttons' },
          h('button', { type: 'button', class: 'snx-pdf-btn', 'data-testid': 'pdf-signature-clear', onclick: () => ((strokes.length = 0), redraw()) }, t('Clear')),
          h('button', { type: 'button', class: 'snx-pdf-btn', 'data-testid': 'pdf-signature-cancel', onclick: () => finish(null) }, t('Cancel')),
          h('button', { type: 'button', class: 'snx-pdf-btn primary', 'data-testid': 'pdf-signature-ok', onclick: () => finish(normalizeSignature(strokes)) }, t('Use signature'))
        )
      )
    );
    modal.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Escape') finish(null);
    });
    host.append(modal);
  });
}
