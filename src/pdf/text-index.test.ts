import { describe, expect, it } from 'vitest';
import { buildPageText, findInPage, normalize, normalizeQuery, rawToItem, segmentsByItem } from './text-index';

describe('text-index', () => {
  it('normalises whitespace, ligatures, soft hyphens and hyphenated line breaks', () => {
    const n = normalize('  a  b\nﬁne co­op ship-\nment');
    expect(n.norm).toBe('a b fine coop ship-ment');
    // every output char maps back to a raw index
    expect(n.toRaw.length).toBe(n.norm.length);
    expect('  a  b\nﬁne'[n.toRaw[4]]).toBe('ﬁ');
    expect(n.lower.length).toBe(n.norm.length);
  });

  it('lower-cases char by char without changing length', () => {
    const n = normalize('İstanbul ABC');
    expect(n.lower.length).toBe(n.norm.length);
    expect(n.lower.endsWith('abc')).toBe(true);
  });

  it('maps hits back to items, across item boundaries', () => {
    const pt = buildPageText([{ str: 'Gross ' }, { str: 'weight', hasEOL: true }, { str: '1000 kg' }]);
    const hits = findInPage(pt, 0, normalizeQuery('weight 1000', false));
    expect(hits).toHaveLength(1);
    expect(hits[0].start).toEqual({ item: 1, offset: 0 });
    expect(hits[0].end).toEqual({ item: 2, offset: 4 });
    expect(rawToItem(pt, 0)).toEqual({ item: 0, offset: 0 });
  });

  it('is case-insensitive by default and case-sensitive on request', () => {
    const pt = buildPageText([{ str: 'Container container CONTAINER' }]);
    expect(findInPage(pt, 0, normalizeQuery('container', false))).toHaveLength(3);
    expect(findInPage(pt, 0, normalizeQuery('container', true), { caseSensitive: true })).toHaveLength(1);
  });

  it('honours whole-word matching', () => {
    const pt = buildPageText([{ str: 'seal sealed unseal seal.' }]);
    expect(findInPage(pt, 0, 'seal')).toHaveLength(4);
    const ww = findInPage(pt, 0, 'seal', { wholeWord: true });
    expect(ww.map((h) => h.start.offset)).toEqual([0, 19]);
  });

  it('counts non-overlapping hits', () => {
    const pt = buildPageText([{ str: 'aaaa' }]);
    expect(findInPage(pt, 0, 'aa')).toHaveLength(2);
  });

  it('matches a ligature in the page with plain letters in the query', () => {
    const pt = buildPageText([{ str: 'oﬃce' }]);
    const h = findInPage(pt, 0, normalizeQuery('office', false));
    expect(h).toHaveLength(1);
    expect(h[0].end).toEqual({ item: 0, offset: 4 });
  });

  it('empty query finds nothing', () => {
    expect(findInPage(buildPageText([{ str: 'x' }]), 0, normalizeQuery('   ', false))).toEqual([]);
  });

  it('splits hits into per-item highlight segments', () => {
    const pt = buildPageText([{ str: 'abc ' }, { str: 'def' }, { str: 'abc' }]);
    const hits = findInPage(pt, 0, normalizeQuery('c de', false)).concat(findInPage(pt, 0, 'abc'));
    const lens = [4, 3, 3];
    const segs = segmentsByItem(hits, (i) => lens[i]);
    expect(segs.get(0)).toEqual([
      { from: 0, to: 3, match: 1 },
      { from: 2, to: 4, match: 0 },
    ]);
    expect(segs.get(1)).toEqual([{ from: 0, to: 2, match: 0 }]);
    expect(segs.get(2)).toEqual([{ from: 0, to: 3, match: 2 }]);
  });
});
