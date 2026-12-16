import { describe, expect, it } from 'vitest';
import { FixedMeasurer, LayoutEngine } from '../layout';
import { insertText, paragraphLength, paragraphs, splitParagraph } from '../model';
import { docWith, para, words } from '../layout/test-doc';

/** Lines of every page, for comparing an incremental layout with a fresh one. */
function dump(e: LayoutEngine): string[] {
  return e.pages.map((p) => `${p.index}/${p.number}:` + p.lines.map((l) => l.pl.para.id + '@' + l.line.start + '-' + l.line.end).join(','));
}

describe('incremental layout while editing', () => {
  it('matches a fresh layout when keystrokes arrive while an earlier incremental pass is unfinished', () => {
    const m = new FixedMeasurer(0.5);
    for (let n = 8; n <= 60; n += 4) {
      const blocks = [];
      for (let i = 0; i < 120; i++) blocks.push(para(`P${i} ` + words(n)));
      const doc = docWith(blocks);
      const eng = new LayoutEngine(doc, { measurer: m });
      eng.layoutAll();
      const target = [...paragraphs(doc.body.blocks)][2];
      // Enter near the top (structure change), only the visible pages laid out, then type.
      const r = splitParagraph(doc, { para: target.id, offset: paragraphLength(target) });
      eng.invalidate(r.changes);
      eng.ensure(2);
      let pos = r.caret!;
      for (const ch of 'abc') {
        const t = insertText(doc, pos, ch);
        pos = t.caret!;
        eng.invalidate(t.changes);
        eng.ensure(2);
        expect(eng.pages.every((p, i) => p.index === i && (i === 0 || p.start.flat >= eng.pages[i - 1].start.flat)), `n=${n}`).toBe(true);
      }
      eng.layoutAll();
      const fresh = new LayoutEngine(doc, { measurer: m });
      fresh.layoutAll();
      expect(dump(eng), `n=${n}`).toEqual(dump(fresh));
    }
  });
});
