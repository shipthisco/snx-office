import { describe, expect, it } from 'vitest';
import { blankPdf, deletePages, initialPages, insertPages, isIdentity, movePages, remapIndices, rotatePages } from './pages';

const keys = (l: { key: number }[]) => l.map((e) => e.key);

describe('page list operations', () => {
  const base = initialPages(5);
  it('starts as identity', () => {
    expect(isIdentity(base, 5)).toBe(true);
    expect(isIdentity(base, 4)).toBe(false);
  });
  it('rotates selected pages and normalises', () => {
    const r = rotatePages(base, [1, 3], -90);
    expect(r.map((e) => e.rotate)).toEqual([0, 270, 0, 270, 0]);
    expect(isIdentity(r, 5)).toBe(false);
    expect(rotatePages(r, [1], 90)[1].rotate).toBe(0);
  });
  it('deletes pages', () => {
    expect(keys(deletePages(base, [0, 4]))).toEqual([1, 2, 3]);
  });
  it('moves a block of pages before an index', () => {
    expect(keys(movePages(base, [3, 4], 0))).toEqual([3, 4, 0, 1, 2]);
    expect(keys(movePages(base, [0], 5))).toEqual([1, 2, 3, 4, 0]);
    expect(keys(movePages(base, [0, 2], 4))).toEqual([1, 3, 0, 2, 4]);
    expect(keys(movePages(base, [1], 1))).toEqual([0, 1, 2, 3, 4]);
  });
  it('inserts pages and remaps old indices', () => {
    const ins = insertPages(base, 2, [{ key: 99, src: 1, index: 0, rotate: 0 }]);
    expect(keys(ins)).toEqual([0, 1, 99, 2, 3, 4]);
    expect(remapIndices(base, ins)).toEqual([0, 1, -1, 2, 3, 4]);
  });
  it('builds a parseable blank page PDF with a correct xref', () => {
    const s = new TextDecoder().decode(blankPdf(612, 792));
    expect(s.startsWith('%PDF-1.4')).toBe(true);
    const xref = Number(/startxref\n(\d+)/.exec(s)![1]);
    expect(s.slice(xref, xref + 4)).toBe('xref');
    const off3 = Number(s.slice(xref).split('\n')[5].slice(0, 10));
    expect(s.slice(off3, off3 + 7)).toBe('3 0 obj');
    expect(s).toContain('/MediaBox [0 0 612 792]');
  });
});
