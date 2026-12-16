import { describe, expect, it } from 'vitest';
import { UndoManager } from '../../core/undo';
import { AnnotStore } from './store';
import { importAnnot, pdfDateToIso } from './import';
import { FormStore } from '../forms/store';
import type { Annot } from './model';

const mk = (id: string, page = 0): Annot => ({ id, kind: 'rect', page, rect: [0, 0, 10, 10], color: '#000000', opacity: 1, width: 1, author: 'me', created: '', modified: '', contents: '' });

function setup() {
  const undo = new UndoManager(500, 0);
  let depth = 0;
  const store = new AnnotStore(undo, (d) => (depth += d));
  const changes: number[][] = [];
  store.events.on('change', (e) => changes.push([...e.pages]));
  return { undo, store, changes, depth: () => depth };
}

describe('AnnotStore', () => {
  it('adds, updates and removes with undo/redo and per-page change events', () => {
    const { undo, store, changes, depth } = setup();
    store.add(mk('a', 3));
    store.update({ ...store.get('a')!, color: '#ff0000' });
    expect(store.get('a')!.color).toBe('#ff0000');
    store.remove('a');
    expect(store.onPage(3)).toHaveLength(0);
    expect(depth()).toBe(3);
    undo.undo();
    expect(store.get('a')!.color).toBe('#ff0000');
    undo.undo();
    expect(store.get('a')!.color).toBe('#000000');
    undo.undo();
    expect(store.get('a')).toBeUndefined();
    expect(depth()).toBe(0);
    undo.redo();
    expect(store.onPage(3)).toHaveLength(1);
    expect(changes.every((p) => p.length === 1 && p[0] === 3)).toBe(true);
  });

  it('tracks originals: pristine until edited, hidden when edited or deleted', () => {
    const { undo, store } = setup();
    const orig = importAnnot({ subtype: 'Square', id: '12R', rect: [0, 0, 50, 50], color: [255, 0, 0] }, 0)!;
    store.importPage(0, [orig]);
    store.importPage(0, [orig]); // idempotent
    expect(store.all()).toHaveLength(1);
    expect(store.authored()).toHaveLength(0);
    expect(store.hiddenSources().size).toBe(0);
    store.update({ ...store.get(orig.id)!, rect: [10, 10, 60, 60] });
    expect(store.hiddenSources().get('12R')).toBe(0);
    expect(store.authored()).toHaveLength(1);
    undo.undo();
    expect(store.hiddenSources().size).toBe(0);
    store.remove(orig.id);
    expect(store.hiddenSources().get('12R')).toBe(0);
    undo.undo();
    expect(store.hiddenSources().size).toBe(0);
    expect(store.get(orig.id)!.pristine).toBe(true);
  });

  it('refuses edits when read-only', () => {
    const { store } = setup();
    store.setReadOnly(true);
    store.add(mk('x'));
    expect(store.all()).toHaveLength(0);
  });
});

describe('import from pdf.js data', () => {
  it('parses PDF dates', () => {
    expect(pdfDateToIso("D:20261215093000+01'00'")).toBe('2026-12-15T08:30:00.000Z');
    expect(pdfDateToIso('D:2026')).toBe('2026-01-01T00:00:00.000Z');
    expect(pdfDateToIso('garbage')).toBe('');
  });
  it('maps markup quads, ink, lines with arrows and locks stamps', () => {
    const hl = importAnnot({ subtype: 'Highlight', id: '5R', rect: [0, 0, 100, 20], quadPoints: [0, 20, 100, 20, 0, 0, 100, 0], titleObj: { str: 'Ann' } }, 7)!;
    expect(hl.quads).toEqual([[0, 0, 100, 20]]);
    expect(hl.author).toBe('Ann');
    expect(hl.page).toBe(7);
    const ink = importAnnot({ subtype: 'Ink', id: '6R', rect: [0, 0, 10, 10], inkLists: [new Float32Array([1, 2, 3, 4])] }, 0)!;
    expect(ink.paths).toEqual([[1, 2, 3, 4]]);
    const ar = importAnnot({ subtype: 'Line', id: '7R', rect: [0, 0, 10, 10], lineCoordinates: [0, 0, 10, 10], lineEndings: ['None', 'OpenArrow'] }, 0)!;
    expect(ar.kind).toBe('arrow');
    expect(importAnnot({ subtype: 'Stamp', id: '8R', rect: [0, 0, 10, 10] }, 0)!.locked).toBe(true);
    expect(importAnnot({ subtype: 'Link', id: '9R', rect: [0, 0, 10, 10] }, 0)).toBeNull();
    expect(importAnnot({ subtype: 'Widget', id: '10R', rect: [0, 0, 10, 10] }, 0)).toBeNull();
  });
});

describe('FormStore', () => {
  it('seeds from the file, merges typing into one undo step and reports only changes', () => {
    let now = 0;
    const undo = new UndoManager(500, 800, () => now);
    let depth = 0;
    const f = new FormStore(undo, (d) => (depth += d));
    f.seed('name', 'text', '');
    f.seed('dg', 'checkbox', 'Off');
    f.seed('name', 'text', 'ignored');
    expect(f.changes()).toEqual([]);
    f.set('name', 'A', 'name');
    now = 100;
    f.set('name', 'AB', 'name');
    f.set('dg', 'Yes');
    expect(f.changes()).toEqual([
      { name: 'name', type: 'text', value: 'AB' },
      { name: 'dg', type: 'checkbox', value: 'Yes' },
    ]);
    undo.undo();
    undo.undo();
    expect(f.get('name')).toBe('');
    expect(f.changes()).toEqual([]);
    expect(depth).toBe(0);
  });
});
