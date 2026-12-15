import { describe, expect, it } from 'vitest';
import { UndoManager } from '../../core/undo';
import { FormStore, fieldKey } from './store';

describe('FormStore', () => {
  it('keeps same-named fields of merged files apart and reports their source', () => {
    const undo = new UndoManager();
    const s = new FormStore(undo, () => undefined);
    s.seed(fieldKey(0, 'name'), 'text', '');
    s.seed(fieldKey(3, 'name'), 'text', '', { name: 'name', src: 3 });
    s.set(fieldKey(0, 'name'), 'Original');
    s.set(fieldKey(3, 'name'), 'Merged');
    expect(s.changes()).toEqual([
      { name: 'name', type: 'text', value: 'Original' },
      { name: 'name', src: 3, type: 'text', value: 'Merged' },
    ]);
    undo.undo();
    expect(s.changes()).toHaveLength(1);
  });
});
