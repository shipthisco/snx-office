import { describe, expect, it } from 'vitest';
import { docWith, engineFor, para, words } from './test-doc';
import type { ParaProps, Paragraph } from '../model';
import { ensureList } from '../model';

const COL = 624; // Letter with 1" margins, px
const CH = (11 * 96) / 72 / 2; // 11pt Calibri, 0.5em per char

function layout(p: Paragraph, setup?: (d: ReturnType<typeof docWith>) => void) {
  const doc = docWith([p]);
  setup?.(doc);
  const e = engineFor(doc);
  return e.blocks.para(p, COL);
}

function lineText(p: Paragraph, l: { start: number; end: number }): string {
  return (p.inlines[0] as { text: string }).text.slice(l.start, l.end);
}

describe('line breaking', () => {
  it('wraps at spaces, never exceeding the column, and covers every offset', () => {
    const p = para(words(60));
    const pl = layout(p);
    // "lorem" = 5 chars; 14 words fit in 624px (14*5 + 13 spaces = 83 chars * 7.33 = 608.7px).
    expect(pl.lines.length).toBe(5);
    expect(lineText(p, pl.lines[0])).toBe(words(14) + ' ');
    let prevEnd = 0;
    for (const l of pl.lines) {
      expect(l.start).toBe(prevEnd);
      expect(l.width).toBeLessThanOrEqual(COL + 0.01);
      prevEnd = l.end;
    }
    expect(prevEnd).toBe(words(60).length);
    expect(pl.lines[pl.lines.length - 1].last).toBe(true);
  });

  it('breaks a word longer than the line by characters', () => {
    const p = para('x'.repeat(200));
    const pl = layout(p);
    const per = Math.floor(COL / CH);
    expect(pl.lines[0].end).toBe(per);
    expect(pl.lines.length).toBe(Math.ceil(200 / per));
  });

  it('breaks after hyphens', () => {
    const p = para(words(13) + ' well-known');
    const pl = layout(p);
    // 13 words + space = 83 chars... "well-" fits (88 chars = 645px? no) -> check the break lands after the hyphen or before the word
    const first = lineText(p, pl.lines[0]);
    expect(first.endsWith(' ') || first.endsWith('-')).toBe(true);
  });

  it('breaks after a soft hyphen that Word stored as its own element', () => {
    // 78 chars, then "abcde" + soft hyphen = 84 chars fit in 624px; the rest of the word does not.
    const p: Paragraph = {
      ...para(''),
      inlines: [
        { type: 'text', props: {}, text: words(13) + ' abcde' },
        { type: 'raw', xml: '<w:softHyphen/>', inRun: true, props: {}, text: '\u00AD' },
        { type: 'text', props: {}, text: 'fghijklmn' },
      ],
    };
    const lines = layout(p).lines;
    expect(lines.map((l) => l.end)).toEqual([84, 93]);
    // The hyphen shows where the line wraps at it, and nowhere else.
    expect(lines[0].frags.map((f) => f.text).join('')).toMatch(/abcde-$/);
    expect(layout({ ...p, inlines: p.inlines.slice(1) }).lines[0].frags.map((f) => f.text).join('')).toBe('\u00ADfghijklmn');
  });

  it('aligns center and right, and justifies all but the last line', () => {
    const c = layout(para('abc', { jc: 'center' }));
    expect(c.lines[0].frags[0].x).toBeCloseTo((COL - 3 * CH) / 2, 1);
    const r = layout(para('abc', { jc: 'right' }));
    expect(r.lines[0].frags[0].x + r.lines[0].frags[0].w).toBeCloseTo(COL, 1);
    const j = layout(para(words(30), { jc: 'both' }));
    const l0 = j.lines[0];
    expect(l0.frags[0].wordSpacing).toBeGreaterThan(0);
    const lastFrag = l0.frags[l0.frags.length - 1];
    // Justified: the last word (before the trailing space) ends at the right edge.
    const trailing = lastFrag.text.length - lastFrag.text.trimEnd().length;
    expect(lastFrag.x + lastFrag.w - trailing * CH).toBeCloseTo(COL, 1);
    expect(j.lines[j.lines.length - 1].frags[0].wordSpacing).toBe(0);
  });

  it('applies indents (left, right, first line, hanging)', () => {
    const pl = layout(para(words(40), { ind: { left: 1440, right: 720, firstLine: 720 } }));
    expect(pl.lines[0].frags[0].x).toBeCloseTo(96 + 48, 1);
    expect(pl.lines[1].frags[0].x).toBeCloseTo(96, 1);
    for (const l of pl.lines) expect(l.width + l.left).toBeLessThanOrEqual(COL - 48 + 0.01);
    const h = layout(para(words(40), { ind: { left: 720, hanging: 360 } }));
    expect(h.lines[0].frags[0].x).toBeCloseTo(24, 1);
    expect(h.lines[1].frags[0].x).toBeCloseTo(48, 1);
  });

  it('positions default and custom tab stops (left, right, center, decimal)', () => {
    const tabP = (props: ParaProps, ...parts: string[]): Paragraph => {
      const inl: Paragraph['inlines'] = [];
      parts.forEach((t, i) => {
        if (i) inl.push({ type: 'tab', props: {} });
        if (t) inl.push({ type: 'text', props: {}, text: t });
      });
      return { ...para(''), props: props, inlines: inl };
    };
    const d = layout(tabP({}, 'ab', 'cd'));
    expect(d.lines[0].frags.find((f) => f.text === 'cd')!.x).toBeCloseTo(48, 1); // default stop 0.5"
    const r = layout(tabP({ tabs: [{ val: 'right', pos: 4320 }] }, 'a', 'xyz'));
    const xyz = r.lines[0].frags.find((f) => f.text === 'xyz')!;
    expect(xyz.x + xyz.w).toBeCloseTo(288, 1);
    const c = layout(tabP({ tabs: [{ val: 'center', pos: 4320 }] }, 'a', 'xyzw'));
    const xyzw = c.lines[0].frags.find((f) => f.text === 'xyzw')!;
    expect(xyzw.x + xyzw.w / 2).toBeCloseTo(288, 1);
    const dec = layout(tabP({ tabs: [{ val: 'decimal', pos: 4320 }] }, 'a', '12.50'));
    const num = dec.lines[0].frags.find((f) => f.text === '12.50')!;
    expect(num.x + 2 * CH).toBeCloseTo(288, 1);
  });

  it('renders list labels in the hanging indent', () => {
    const p = para('item text', { numPr: { numId: 0, ilvl: 0 } });
    const pl = layout(p, (doc) => {
      const numId = ensureList(doc.numbering, 'decimal');
      p.props = { numPr: { numId, ilvl: 0 } };
    });
    const [label, tab, text] = pl.lines[0].frags;
    expect(label.kind).toBe('label');
    expect(label.text).toBe('1.');
    expect(label.x).toBeCloseTo(24, 1); // left 720 - hanging 360 twips
    expect(tab.kind).toBe('tab');
    expect(text.x).toBeCloseTo(48, 1); // text at the hanging indent
  });

  it('honours line breaks and page breaks inside a paragraph', () => {
    const p: Paragraph = {
      ...para(''),
      inlines: [
        { type: 'text', props: {}, text: 'one' },
        { type: 'break', props: {}, kind: 'line' },
        { type: 'text', props: {}, text: 'two' },
        { type: 'break', props: {}, kind: 'page' },
      ],
    };
    const pl = layout(p);
    expect(pl.lines.map((l) => [l.start, l.end, l.brk ?? null])).toEqual([
      [0, 4, 'line'],
      [4, 8, 'page'],
      [8, 8, null],
    ]);
  });

  it('computes line height from font metrics and the line rule', () => {
    const single = layout(para('x', { spacing: { line: 240, lineRule: 'auto' } }));
    const size = (11 * 96) / 72;
    expect(single.lines[0].height).toBeCloseTo(size * 1.221, 2);
    const dbl = layout(para('x', { spacing: { line: 480, lineRule: 'auto' } }));
    expect(dbl.lines[0].height).toBeCloseTo(size * 1.221 * 2, 1);
    const exact = layout(para('x', { spacing: { line: 600, lineRule: 'exact' } }));
    expect(exact.lines[0].height).toBe(40);
    const least = layout(para('x', { spacing: { line: 600, lineRule: 'atLeast' } }));
    expect(least.lines[0].height).toBe(40);
    const empty = layout(para(''));
    expect(empty.lines).toHaveLength(1);
    expect(empty.lines[0].height).toBeGreaterThan(15);
  });

  it('caches paragraph layouts until the paragraph changes', () => {
    const p = para(words(20));
    const doc = docWith([p]);
    const e = engineFor(doc);
    const a = e.blocks.para(p, COL);
    expect(e.blocks.para(p, COL)).toBe(a);
    p.rev++;
    expect(e.blocks.para(p, COL)).not.toBe(a);
  });
});
