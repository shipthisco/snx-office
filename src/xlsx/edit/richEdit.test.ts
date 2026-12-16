import { describe, expect, it } from 'vitest';
import { editRuns } from './richEdit';

const B = { b: true };
const I = { i: true, sz: 16 };
const runs = [{ text: 'plain ' }, { text: 'bold red', font: B }, { text: ' big', font: I }];

describe('editRuns', () => {
  it('append goes to the last run', () => {
    expect(editRuns(runs, 'plain bold red big!')).toEqual([{ text: 'plain ' }, { text: 'bold red', font: B }, { text: ' big!', font: I }]);
  });
  it('insert inside a run takes its format; deletions keep the rest', () => {
    expect(editRuns(runs, 'plain bold, red big')).toEqual([{ text: 'plain ' }, { text: 'bold, red', font: B }, { text: ' big', font: I }]);
    expect(editRuns(runs, 'plain  big')).toEqual([{ text: 'plain ' }, { text: ' big', font: I }]);
    expect(editRuns(runs, 'Xplain bold red big')[0]).toEqual({ text: 'Xplain ' });
  });
  it('replacing everything keeps the first run format', () => {
    expect(editRuns(runs, 'new')).toEqual([{ text: 'new' }]);
  });
});
