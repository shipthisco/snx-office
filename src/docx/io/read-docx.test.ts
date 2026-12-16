import { describe, expect, it } from 'vitest';
import { readDocx } from './read-docx';
import { fixture } from './test-util';
import { StyleResolver } from '../model/styles';
import { ListLabeler } from '../model/numbering';
import { paragraphText } from '../model/inlines';
import { headerFooterFor, paragraphs, sections } from '../model/document';
import type { DocxDocument, Paragraph, Table, TextRun } from '../model/types';


function paras(doc: DocxDocument): Paragraph[] {
  return doc.body.blocks.filter((b): b is Paragraph => b.type === 'p');
}
function byText(doc: DocxDocument, t: string): Paragraph {
  const p = [...paragraphs(doc.body.blocks)].find((x) => paragraphText(x).startsWith(t));
  if (!p) throw new Error('no paragraph ' + t);
  return p;
}

describe('readDocx: simple.docx', () => {
  it('reads two paragraphs with a bold run and the section', () => {
    const doc = readDocx(fixture('simple.docx'));
    const ps = paras(doc);
    expect(ps.map((p) => paragraphText(p))).toEqual(['Hello world', 'Second paragraph']);
    expect((ps[1].inlines[0] as TextRun).props.b).toBe(true);
    expect(doc.finalSection.pgSz).toEqual({ w: 12240, h: 15840 });
    expect(doc.finalSection.pgMar).toMatchObject({ top: 1440, left: 1800, right: 1800 });
    expect(doc.index.blocks.get(ps[0].id)).toBe(ps[0]);
  });
});

describe('readDocx: invoice.docx', () => {
  const doc = readDocx(fixture('invoice.docx'));
  const res = new StyleResolver(doc);

  it('reads heading styles and resolves them through basedOn + theme', () => {
    const title = byText(doc, 'Commercial Invoice');
    expect(title.props.styleId).toBe('Title');
    const h1 = byText(doc, 'Shipment details');
    expect(h1.props.styleId).toBe('Heading1');
    const rp = res.paragraph(h1.props);
    expect(rp.keepNext).toBe(true);
    expect(rp.spacingBefore).toBe(480);
    expect(rp.outlineLvl).toBe(0);
    const rr = res.run((h1.inlines[0] as TextRun).props, rp.styleId);
    expect(rr.bold).toBe(true);
    expect(rr.sz).toBe(28);
    expect(rr.font).toBe('Calibri'); // majorHAnsi in this theme
    // accent1 4F81BD shaded by BF ≈ Word's cached 365F91 (within rounding)
    const want = [0x36, 0x5f, 0x91];
    const got = [0, 2, 4].map((i) => parseInt(rr.color!.slice(i, i + 2), 16));
    got.forEach((g, i) => expect(Math.abs(g - want[i])).toBeLessThanOrEqual(2));
  });

  it('reads direct run formatting', () => {
    const p = byText(doc, 'Invoice number');
    const bold = p.inlines[1] as TextRun;
    expect(bold.text).toBe('INV-2026-0042');
    expect(bold.props.b).toBe(true);
    const fmt = byText(doc, 'Italic');
    const runs = fmt.inlines as TextRun[];
    expect(runs[0].props.i).toBe(true);
    expect(runs[1].props.u?.val).toBe('single');
    expect(runs[2].props.color?.val).toBe('C01010');
    expect(runs[2].props.sz).toBe(28);
    expect(runs[3].props.rFonts?.ascii).toBe('Courier New');
    const n = res.paragraph(p.props);
    expect(n.styleId).toBe('Normal');
    expect(n.spacingAfter).toBe(200);
    expect(n.line).toBe(276);
    expect(res.run(runs[0].props, n.styleId).font).toBe('Cambria'); // minorHAnsi
  });

  it('reads alignment', () => {
    expect(byText(doc, 'Centered').props.jc).toBe('center');
    expect(byText(doc, 'Right aligned').props.jc).toBe('right');
  });

  it('computes bullet and numbered list labels', () => {
    const labels = new ListLabeler(doc, res);
    const bullets = ['Port of loading', 'Port of discharge', 'Incoterm'].map((t) => labels.labelFor(byText(doc, t).id));
    for (const b of bullets) {
      expect(b?.isBullet).toBe(true);
      expect(b?.text).toBe('•');
    }
    const nums = ['Book the container', 'Load cargo', 'Issue bill'].map((t) => labels.labelFor(byText(doc, t).id)?.text);
    expect(nums).toEqual(['1.', '2.', '3.']);
    const lvl = res.paragraph(byText(doc, 'Load cargo').props);
    expect(lvl.indLeft).toBe(360);
    expect(lvl.firstLine).toBe(-360);
    expect(labels.labelFor(byText(doc, 'Centered').id)).toBeUndefined();
  });

  it('reads the 4x4 table', () => {
    const t = doc.body.blocks.find((b): b is Table => b.type === 'tbl')!;
    expect(t.grid).toEqual([2160, 2160, 2160, 2160]);
    expect(t.rows.length).toBe(4);
    expect(t.rows.every((r) => r.cells.length === 4)).toBe(true);
    expect(t.props.style).toBe('TableGrid');
    expect(t.props.look?.firstRow).toBe(true);
    const cellText = t.rows.map((r) => r.cells.map((c) => paragraphText(c.blocks[0] as Paragraph)));
    expect(cellText[0]).toEqual(['Description', 'HS code', 'Qty', 'Amount (USD)']);
    expect(cellText[1][3]).toBe('18,400.00');
    expect(t.rows[0].cells[0].props.w).toEqual({ w: 2160, type: 'dxa' });
    // cell paragraphs are indexed with the cell as their container
    const cp = t.rows[2].cells[1].blocks[0];
    expect(doc.index.parent.get(cp.id)).toBe(t.rows[2].cells[1]);
  });

  it('reads the inline image', () => {
    const img = [...paragraphs(doc.body.blocks)].flatMap((p) => p.inlines).find((i) => i.type === 'image');
    expect(img).toMatchObject({ type: 'image', target: 'word/media/image1.png', cx: 2286000, cy: 1143000, anchor: false, rId: 'rId11' });
    expect(doc.pkg.bytes('word/media/image1.png')?.length).toBeGreaterThan(0);
  });

  it('reads header and footer', () => {
    expect(sections(doc).length).toBe(1);
    const h = headerFooterFor(doc, 0, 'header', 'default');
    const f = headerFooterFor(doc, 0, 'footer', 'default');
    expect(h?.id).toBe('word/header1.xml');
    expect(paragraphText(h!.blocks[0] as Paragraph)).toBe('Acme Logistics — Commercial Invoice');
    expect(paragraphText(f!.blocks[0] as Paragraph)).toBe('Confidential');
    expect((h!.blocks[0] as Paragraph).props.styleId).toBe('Header');
  });

  it('reads the 40 numbered paragraphs', () => {
    const terms = paras(doc).filter((p) => /^\d+\. Payment/.test(paragraphText(p)));
    expect(terms.length).toBe(40);
    expect(paragraphText(terms[39]).startsWith('40. ')).toBe(true);
  });

  it('interns identical formatting', () => {
    const ps = paras(doc);
    const a = ps.find((p) => paragraphText(p).startsWith('Port of loading'))!;
    const b = ps.find((p) => paragraphText(p).startsWith('Port of discharge'))!;
    expect(a.props).toBe(b.props);
  });
});
