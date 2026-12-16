import { describe, expect, it } from 'vitest';
import { createEmptyDocument } from '../io/empty';
import { computeLabels, createAbstractNum, createNum, ensureList, formatNumber, mapBulletChar, ListLabeler } from './numbering';
import { StyleResolver } from './styles';
import { emptyParagraph, setParagraphProps, splitParagraph } from './edit';
import { applyOps } from './ops';
import type { Paragraph } from './types';

describe('formatNumber', () => {
  it('formats Word number formats', () => {
    expect(formatNumber(4, 'decimal')).toBe('4');
    expect(formatNumber(4, 'decimalZero')).toBe('04');
    expect(formatNumber(14, 'upperRoman')).toBe('XIV');
    expect(formatNumber(1994, 'lowerRoman')).toBe('mcmxciv');
    expect(formatNumber(1, 'lowerLetter')).toBe('a');
    expect(formatNumber(27, 'upperLetter')).toBe('AA');
    expect(formatNumber(53, 'lowerLetter')).toBe('aaa');
    expect(formatNumber(22, 'ordinal')).toBe('22nd');
    expect(formatNumber(12, 'ordinal')).toBe('12th');
    expect(formatNumber(21, 'cardinalText')).toBe('Twenty-one');
    expect(formatNumber(3, 'ordinalText')).toBe('Third');
    expect(formatNumber(3, 'decimalEnclosedCircle')).toBe('③');
  });

  it('maps symbol-font bullets to Unicode', () => {
    expect(mapBulletChar('', 'Symbol').text).toBe('•');
    expect(mapBulletChar('', 'Wingdings').text).toBe('▪');
    expect(mapBulletChar('o', 'Courier New')).toEqual({ text: 'o', symbolMapped: false });
  });
});

describe('list labels', () => {
  function setup(): { doc: ReturnType<typeof createEmptyDocument>; res: StyleResolver; add: (ilvl: number, numId: number) => Paragraph } {
    const doc = createEmptyDocument();
    const res = new StyleResolver(doc);
    const blocks = doc.body.blocks;
    blocks.length = 0;
    const add = (ilvl: number, numId: number): Paragraph => {
      const p = emptyParagraph({ numPr: { numId, ilvl } });
      blocks.push(p);
      return p;
    };
    return { doc, res, add };
  }

  it('counts multi-level lists with %1.%2. and restarts deeper levels', () => {
    const { doc, res, add } = setup();
    const abs = createAbstractNum(doc.numbering, 'decimal');
    Object.assign(doc.numbering.abstracts.get(abs)!.levels[1], { lvlText: '%1.%2.', numFmt: 'decimal' });
    const num = createNum(doc.numbering, abs);
    const ps = [add(0, num), add(1, num), add(1, num), add(0, num), add(1, num), add(2, num)];
    const labels = computeLabels(doc, res, doc.body.blocks);
    expect(ps.map((p) => labels.get(p.id)?.text)).toEqual(['1.', '1.1.', '1.2.', '2.', '2.1.', 'i.']);
  });

  it('shares counters across nums of one abstract; startOverride restarts', () => {
    const { doc, res, add } = setup();
    const abs = createAbstractNum(doc.numbering, 'decimal');
    const n1 = createNum(doc.numbering, abs);
    const n2 = createNum(doc.numbering, abs);
    const n3 = createNum(doc.numbering, abs, 1);
    const ps = [add(0, n1), add(0, n1), add(0, n2), add(0, n3), add(0, n3), add(0, 0)];
    const labels = computeLabels(doc, res, doc.body.blocks);
    expect(ps.map((p) => labels.get(p.id)?.text)).toEqual(['1.', '2.', '3.', '1.', '2.', undefined]);
  });

  it('bullet lists and the cached labeler follow listVersion', () => {
    const doc = createEmptyDocument();
    const res = new StyleResolver(doc);
    const p = doc.body.blocks[0] as Paragraph;
    const labeler = new ListLabeler(doc, res);
    expect(labeler.labelFor(p.id)).toBeUndefined();
    const bullet = ensureList(doc.numbering, 'bullet');
    expect(ensureList(doc.numbering, 'bullet')).toBe(bullet);
    const r = setParagraphProps(doc, [p.id], { numPr: { numId: bullet, ilvl: 0 } });
    expect(labeler.labelFor(p.id)).toMatchObject({ text: '•', isBullet: true });
    const s = splitParagraph(doc, { para: p.id, offset: 0 });
    expect(labeler.labelFor(s.caret!.para)?.text).toBe('•');
    applyOps(doc, s.inverse);
    applyOps(doc, r.inverse);
    expect(labeler.labelFor(p.id)).toBeUndefined();
    // the list indentation comes from the numbering level
    setParagraphProps(doc, [p.id], { numPr: { numId: bullet, ilvl: 1 } });
    expect(res.paragraph((doc.body.blocks[0] as Paragraph).props)).toMatchObject({ indLeft: 1440, firstLine: -360, ilvl: 1 });
  });
});

describe('style resolution', () => {
  it('toggle properties XOR between paragraph and character styles; direct wins', () => {
    const doc = createEmptyDocument();
    doc.styles.styles.set('Strong', { id: 'Strong', type: 'character', rPr: { b: true } });
    const res = new StyleResolver(doc);
    const h = res.paragraph({ styleId: 'Heading1' });
    doc.styles.styles.get('Heading1')!.rPr = { ...doc.styles.styles.get('Heading1')!.rPr, b: true };
    res.invalidate();
    expect(res.run({}, h.styleId).bold).toBe(true);
    expect(res.run({ rStyle: 'Strong' }, h.styleId).bold).toBe(false);
    expect(res.run({ rStyle: 'Strong', b: true }, h.styleId).bold).toBe(true);
    expect(res.run({ rStyle: 'Strong' }, 'Normal').bold).toBe(true);
  });

  it('caches resolved props by props identity', () => {
    const doc = createEmptyDocument();
    const res = new StyleResolver(doc);
    const props = { b: true };
    expect(res.run(props, 'Normal')).toBe(res.run(props, 'Normal'));
    const pp = { styleId: 'Heading2' };
    expect(res.paragraph(pp)).toBe(res.paragraph(pp));
    expect(res.paragraph(pp).spacingBefore).toBe(40);
    expect(res.run({}, 'Heading2')).toMatchObject({ font: 'Calibri Light', sz: 26, color: '2F5496' });
    expect(res.run({}, 'Normal')).toMatchObject({ font: 'Calibri', sz: 22, color: null });
  });
});
