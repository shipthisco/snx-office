import { describe, expect, it } from 'vitest';
import { canMove, canResize, hexToRgb, mergeLineRects, normalize, resize, rgbToHex, simplifyPath, translate, wrapText, type Annot } from './model';
import { clientToPdf, pdfToClient, type PageFrame } from './coords';
import { resizeRect } from './render';
import { quadPoints, appearanceContent } from '../save/appearance';

const base: Annot = { id: 'a', kind: 'ink', page: 0, rect: [0, 0, 0, 0], color: '#ff0000', opacity: 1, width: 2, author: '', created: '', modified: '', contents: '' };

describe('annotation geometry', () => {
  it('normalizes bounds from geometry with stroke padding', () => {
    const a = normalize({ ...base, paths: [[10, 10, 50, 30]] });
    expect(a.rect).toEqual([8, 8, 52, 32]);
    const l = normalize({ ...base, kind: 'line', line: [100, 0, 0, 50] });
    expect(l.rect).toEqual([-2, -2, 102, 52]);
  });
  it('translates every kind of geometry', () => {
    const a = translate(normalize({ ...base, paths: [[10, 10, 50, 30]] }), 5, -5);
    expect(a.paths![0]).toEqual([15, 5, 55, 25]);
    expect(a.rect).toEqual([13, 3, 57, 27]);
    const q = translate({ ...base, kind: 'highlight', quads: [[0, 0, 10, 10]], rect: [0, 0, 10, 10] }, 1, 2);
    expect(q.quads![0]).toEqual([1, 2, 11, 12]);
  });
  it('resizes by mapping geometry onto new bounds', () => {
    const r = resize({ ...base, kind: 'rect', rect: [0, 0, 100, 50] }, [0, 0, 200, 100]);
    expect(r.rect).toEqual([0, 0, 200, 100]);
    const l = resize(normalize({ ...base, kind: 'line', width: 0, line: [0, 0, 100, 100] }), [-1, -1, 201, 201]);
    expect(l.line![2]).toBeGreaterThan(195);
  });
  it('resizeRect keeps a minimum size and moves only the dragged edges', () => {
    expect(resizeRect([0, 0, 100, 100], 'se', 10, -10)).toEqual([0, -10, 110, 100]);
    expect(resizeRect([0, 0, 100, 100], 'w', 200, 0)).toEqual([96, 0, 100, 100]);
  });
  it('limits edits of text markup, notes and locked originals', () => {
    expect(canMove({ ...base, kind: 'highlight' })).toBe(false);
    expect(canResize({ ...base, kind: 'note' })).toBe(false);
    expect(canMove({ ...base, kind: 'stamp', locked: true })).toBe(false);
    expect(canResize({ ...base, kind: 'rect' })).toBe(true);
  });
  it('merges selection rects into one rect per line', () => {
    const rs = mergeLineRects([
      [10, 100, 30, 112],
      [30, 100.5, 60, 111.5],
      [10, 80, 50, 92],
      [0, 0, 0.2, 0.2],
    ]);
    expect(rs).toEqual([
      [10, 100, 60, 112],
      [10, 80, 50, 92],
    ]);
  });
  it('simplifies ink paths but keeps endpoints', () => {
    expect(simplifyPath([0, 0, 0.1, 0.1, 0.2, 0.2, 5, 5, 5.1, 5.1, 10, 10], 1)).toEqual([0, 0, 5, 5, 10, 10]);
  });
  it('wraps text by measured width, keeping newlines and breaking long words', () => {
    const m = (s: string) => s.length * 10;
    expect(wrapText('aa bb cc\ndd', 55, m)).toEqual(['aa bb', 'cc', 'dd']);
    expect(wrapText('abcdefghij', 40, m)).toEqual(['abcd', 'efgh', 'ij']);
  });
  it('converts colours', () => {
    expect(hexToRgb('#ff8000')).toEqual([1, 128 / 255, 0]);
    expect(rgbToHex([255, 128, 0])).toBe('#ff8000');
  });
});

describe('screen <-> PDF mapping', () => {
  const box = { left: 100, top: 50, width: 200, height: 400 };
  for (const rot of [0, 90, 180, 270]) {
    it(`round-trips at ${rot}°`, () => {
      const f: PageFrame = { view: [0, 0, 300, 600], rot, box: rot % 180 ? { left: 100, top: 50, width: 400, height: 200 } : box };
      for (const [x, y] of [
        [0, 0],
        [300, 600],
        [75, 450],
      ]) {
        const [cx, cy] = pdfToClient(f, x, y);
        const [px, py] = clientToPdf(f, cx, cy);
        expect(px).toBeCloseTo(x, 6);
        expect(py).toBeCloseTo(y, 6);
      }
    });
  }
  it('maps the top-left of an unrotated page to the top of user space', () => {
    expect(clientToPdf({ view: [0, 0, 300, 600], rot: 0, box }, 100, 50)).toEqual([0, 600]);
    // rotated 90° clockwise: the top-left of the screen is the bottom-left of the page
    expect(clientToPdf({ view: [0, 0, 300, 600], rot: 90, box: { left: 0, top: 0, width: 600, height: 300 } }, 0, 0)).toEqual([0, 0]);
  });
});

describe('appearance streams', () => {
  const enc = { encode: (s: string) => `(${s})`, width: (s: string, size: number) => s.length * size * 0.5 };
  it('writes Acrobat-ordered quad points', () => {
    expect(quadPoints([[10, 20, 30, 40]])).toEqual([10, 40, 30, 40, 10, 20, 30, 20]);
  });
  it('builds operators for each kind', () => {
    const hl = appearanceContent({ ...base, kind: 'highlight', quads: [[10, 20, 30, 40]], opacity: 0.5 }, { regular: enc, bold: enc }, 'GS0');
    expect(hl).toContain('/GS0 gs');
    expect(hl).toContain('10 20 20 20 re');
    const ft = appearanceContent({ ...base, kind: 'freetext', rect: [0, 0, 100, 40], contents: 'Hi there', fontSize: 10 }, { regular: enc, bold: enc }, null);
    expect(ft).toMatch(/BT[\s\S]*\/Helv 10 Tf[\s\S]*\(Hi there\) Tj[\s\S]*ET/);
    const arrow = appearanceContent(normalize({ ...base, kind: 'arrow', line: [0, 0, 100, 0] }), { regular: enc, bold: enc }, null);
    expect(arrow.match(/ S/g)?.length ?? 0).toBeGreaterThanOrEqual(1);
    const st = appearanceContent({ ...base, kind: 'stamp', rect: [0, 0, 120, 40], label: 'DRAFT' }, { regular: enc, bold: enc }, null);
    expect(st).toContain('(DRAFT) Tj');
  });
});

describe('import of notes without appearance', () => {
  it('marks AP-less sticky notes for overlay painting (pdf.js draws nothing for them)', async () => {
    const { importAnnot } = await import('./import');
    const base = { subtype: 'Text', id: '7R', rect: [100, 600, 120, 620], contentsObj: { str: 'Hi' } };
    const noAp = importAnnot({ ...base, hasAppearance: false, color: null }, 0)!;
    expect(noAp.overlayPaint).toBe(true);
    expect(noAp.color).toBe('#facc15');
    expect(importAnnot({ ...base, hasAppearance: true }, 0)!.overlayPaint).toBeUndefined();
  });
});
