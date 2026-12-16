import { describe, expect, it } from 'vitest';
import type { ImageInline, Paragraph } from '../model';
import { newId } from '../model';
import { docWith, engineFor, para, words } from './test-doc';
import { floatSpec } from './floats';

function anchored(h: string, wrap: string, cx = 1828800, cy = 914400): ImageInline {
  const xml =
    `<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin">${h}</wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${cx}" cy="${cy}"/>${wrap}<wp:docPr id="1" name="Logo"/></wp:anchor></w:drawing>`;
  return { type: 'image', props: {}, cx, cy, anchor: true, xml, target: 'word/media/logo.png' };
}

function withImage(img: ImageInline, text: string): Paragraph {
  return { type: 'p', id: newId('p'), props: {}, inlines: [img, { type: 'text', props: {}, text }], rev: 0 };
}

describe('floating pictures', () => {
  it('parses anchor positioning and wrapping', () => {
    const s = floatSpec(anchored('<wp:align>right</wp:align>', '<wp:wrapSquare wrapText="bothSides"/>'))!;
    expect(s.h).toEqual({ rel: 'margin', align: 'right', offset: 0 });
    expect(s.wrap).toBe('square');
    expect(s.dist.l).toBeCloseTo(12, 1);
  });

  it('places a right-aligned square-wrapped logo at the margin and wraps the text beside it', () => {
    const doc = docWith([withImage(anchored('<wp:align>right</wp:align>', '<wp:wrapSquare wrapText="bothSides"/>'), words(150)), para(words(60))]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const page = engine.pages[0];
    const f = page.floats![0];
    expect(f.x + f.w).toBeCloseTo(page.right, 0);
    expect(f.y).toBeCloseTo(page.top, 0);
    const colW = page.right - page.left;
    const beside = page.lines.filter((l) => l.y < f.y + f.h);
    const below = page.lines.filter((l) => l.y >= f.y + f.h + 12);
    expect(beside.length).toBeGreaterThan(2);
    for (const l of beside) expect(l.x + l.line.right).toBeLessThanOrEqual(f.x - 11);
    expect(below[0].line.right).toBeCloseTo(colW, 0);
    // The picture takes no room in the line.
    expect(beside[0].line.frags.find((x) => x.kind === 'image')?.w ?? 0).toBe(0);
  });

  it('top-and-bottom wrapping pushes the text below the picture; no wrapping overlaps', () => {
    const doc = docWith([withImage(anchored('<wp:posOffset>0</wp:posOffset>', '<wp:wrapTopAndBottom/>'), words(20))]);
    const engine = engineFor(doc);
    engine.layoutAll();
    const page = engine.pages[0];
    const f = page.floats![0];
    const first = page.lines[0];
    expect(first.y + first.line.baseline).toBeGreaterThan(f.y + f.h);
    const doc2 = docWith([withImage(anchored('<wp:posOffset>0</wp:posOffset>', '<wp:wrapNone/>'), words(20))]);
    const e2 = engineFor(doc2);
    e2.layoutAll();
    expect(e2.pages[0].lines[0].y).toBeCloseTo(e2.pages[0].top, 0);
  });
});
