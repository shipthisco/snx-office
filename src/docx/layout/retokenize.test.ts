import { describe, expect, it } from 'vitest';
import { insertText, deleteRange, paragraphLength } from '../model';
import { docWith, engineFor, para } from './test-doc';
import type { LayoutEngine } from './engine';

function lines(e: LayoutEngine): string[] {
  const out: string[] = [];
  for (const pg of e.pages) for (const l of pg.lines) out.push(`${l.line.start}-${l.line.end}:${l.line.frags.map((f) => `${f.start},${f.end},${f.text},${f.x.toFixed(2)}`).join('|')}`);
  return out;
}

describe('incremental tokenization', () => {
  it('matches a fresh layout after random typing and deletions in a long paragraph', () => {
    let seed = 7;
    const rnd = (n: number): number => {
      seed = (seed * 1103515245 + 12345) & 0x7fffffff;
      return seed % n;
    };
    const words: string[] = [];
    for (let i = 0; i < 3000; i++) words.push(i % 50 === 0 ? 'well-known' : i % 77 === 0 ? '中文' : i % 13 === 0 ? 'word  ' : `w${i}`);
    const p = para(words.join(' '));
    const doc = docWith([p]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const pieces = ['x', ' ', 'ab', '-', '  ', 'q r', '字', 'zz-top '];
    for (let step = 0; step < 120; step++) {
      const len = paragraphLength(p);
      const at = rnd(len + 1);
      const r = rnd(3) === 0 && len > 4 ? deleteRange(doc, { para: p.id, offset: at }, { para: p.id, offset: Math.min(len, at + 1 + rnd(4)) }) : insertText(doc, { para: p.id, offset: at }, pieces[rnd(pieces.length)]);
      engine.invalidate(r.changes);
      engine.layoutAll();
      if (step % 10 === 9 || step < 5) {
        const fresh = engineFor(doc);
        fresh.layoutAll();
        expect(lines(engine)).toEqual(lines(fresh));
      }
    }
  });
});
