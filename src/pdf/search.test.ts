import { describe, expect, it, vi } from 'vitest';
import { Emitter } from '../core/emitter';
import { Search, type SearchState } from './search';
import type { Viewer, ViewerEvents } from './viewer';

/** A stand-in for the viewer: N pages of text, extracted asynchronously like the pdf.js worker does. */
function fakeViewer(pages: string[][], current = 0) {
  const events = new Emitter<ViewerEvents>();
  const goToPage = vi.fn();
  const getTextContent = vi.fn();
  const v = {
    events,
    current,
    goToPage,
    scrollIntoView: vi.fn(),
    isIdle: () => true,
    view: () => undefined,
    getPage: async (i: number) => ({
      getTextContent: async () => {
        getTextContent(i);
        await new Promise((r) => setTimeout(r, 0));
        return { items: pages[i].map((str) => ({ str, hasEOL: true })) };
      },
    }),
  };
  return { viewer: v as unknown as Viewer, goToPage, getTextContent };
}

async function until(s: Search): Promise<SearchState> {
  for (let i = 0; i < 1000; i++) {
    const st = s.state();
    if (st.done) return st;
    await new Promise((r) => setTimeout(r, 1));
  }
  throw new Error('search never finished');
}

const doc = Array.from({ length: 50 }, (_, p) => [`Page ${p + 1} container MSKU${100000 + p}`, 'gross weight', 'searchable text']);

describe('Search', () => {
  it('streams results incrementally and finishes with the full count', async () => {
    const { viewer } = fakeViewer(doc);
    const s = new Search(viewer);
    s.reset(doc.length);
    const updates: SearchState[] = [];
    s.events.on('update', (u) => updates.push(u));
    const first = s.find('searchable');
    expect(first).toBe(0); // nothing indexed yet: async
    const st = await until(s);
    expect(st.total).toBe(50);
    expect(st.current).toBe(1);
    expect(updates.some((u) => !u.done)).toBe(true);
  });

  it('answers synchronously once pages are indexed, and re-extracts nothing', async () => {
    const { viewer, getTextContent } = fakeViewer(doc);
    const s = new Search(viewer);
    s.reset(doc.length);
    s.find('x');
    await until(s);
    const calls = getTextContent.mock.calls.length;
    expect(calls).toBe(50);
    expect(s.find('MSKU100049')).toBe(1);
    expect(s.state()).toMatchObject({ total: 1, done: true, current: 1 });
    expect(getTextContent.mock.calls.length).toBe(calls);
  });

  it('starts from the current page and wraps with next/prev', async () => {
    const { viewer, goToPage } = fakeViewer(doc, 10);
    const s = new Search(viewer);
    s.reset(doc.length);
    s.find('gross weight');
    const st = await until(s);
    expect(st.total).toBe(50);
    expect(st.current).toBe(11); // first hit shown is on page 11 (index 10)
    expect(goToPage).toHaveBeenCalledWith(10);
    s.prev();
    expect(s.state().current).toBe(10);
    for (let i = 0; i < 41; i++) s.next();
    expect(s.state().current).toBe(1); // wrapped past the end
    s.prev();
    expect(s.state().current).toBe(50);
  });

  it('a newer query cancels an older one', async () => {
    const { viewer } = fakeViewer(doc);
    const s = new Search(viewer);
    s.reset(doc.length);
    s.find('container');
    s.find('MSKU100007');
    const st = await until(s);
    expect(st.query).toBe('msku100007');
    expect(st.total).toBe(1);
  });

  it('empty query clears', () => {
    const { viewer } = fakeViewer(doc);
    const s = new Search(viewer);
    s.reset(doc.length);
    expect(s.find('')).toBe(0);
    expect(s.state()).toMatchObject({ total: 0, done: true });
  });
});
