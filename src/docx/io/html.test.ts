import { describe, expect, it } from 'vitest';
import { fixture } from './test-util';
import { blocksToHtml, blocksToText, docToHtml, htmlToBlocks, textToBlocks, cssColor } from './html';
import { readDocx } from './read-docx';
import { createEmptyDocument } from './empty';
import { paragraphText } from '../model/inlines';
import { getLevel } from '../model/numbering';
import type { Paragraph, Table, TextRun } from '../model/types';

describe('html export', () => {
  const doc = readDocx(fixture('invoice.docx'));

  it('exports headings, lists, tables, images and formatting', () => {
    const html = docToHtml(doc, { standalone: true, title: 'Invoice' });
    expect(html.startsWith('<!DOCTYPE html>')).toBe(true);
    expect(html).toContain('<h1');
    expect(html).toContain('Shipment details</span></h1>');
    expect(html).toMatch(/<ul style="list-style-type:disc[^"]*"><li><span><span[^>]*>Port of loading/);
    expect(html).toMatch(/<ol[^>]*><li>.*Book the container.*<\/li><li>.*Load cargo/);
    expect(html).toContain('<table');
    expect(html).toContain('18,400.00');
    expect(html).toContain('src="data:image/png;base64,');
    expect(html).toContain('font-weight:bold');
    expect(html).toContain('color:#C01010');
    expect(html).toContain("font-family:'Courier New'");
    expect(html).toContain('text-align:center');
    // well-formed enough for the browser to parse back
    const parsed = new DOMParser().parseFromString(html, 'text/html');
    expect(parsed.querySelectorAll('table tr').length).toBe(4);
    expect(parsed.querySelectorAll('ul li').length).toBe(3);
    expect(parsed.querySelectorAll('ol li').length).toBe(3);
  });

  it('exports plain text', () => {
    const t = blocksToText(doc.body.blocks);
    expect(t.split('\n')[0]).toBe('Commercial Invoice');
    expect(t).toContain('Description\tHS code\tQty\tAmount (USD)');
  });

  it('round-trips its own HTML through the importer', () => {
    const target = createEmptyDocument();
    const blocks = htmlToBlocks(target, blocksToHtml(doc, doc.body.blocks.slice(0, 14)));
    const ps = blocks.filter((b): b is Paragraph => b.type === 'p');
    expect(paragraphText(ps[0])).toBe('Commercial Invoice');
    const bold = ps[1].inlines.find((i) => i.type === 'text' && i.text === 'INV-2026-0042') as TextRun;
    expect(bold.props.b).toBe(true);
    const h1 = ps.find((p) => paragraphText(p) === 'Shipment details')!;
    expect(h1.props.styleId).toBe('Heading1');
    const bullet = ps.find((p) => paragraphText(p).startsWith('Port of loading'))!;
    expect(getLevel(target.numbering, bullet.props.numPr!.numId!, 0)?.numFmt).toBe('bullet');
    const t = blocks.find((b): b is Table => b.type === 'tbl')!;
    expect(t.rows.length).toBe(4);
    expect(t.grid.length).toBe(4);
  });
});

describe('html import', () => {
  const doc = createEmptyDocument();

  it('reads inline formatting and links', () => {
    const [p] = htmlToBlocks(doc, '<p>Plain <b>bold <i>both</i></b> <span style="color:rgb(255,0,0);font-size:14pt">red</span> <a href="https://a.test/">link</a></p>') as Paragraph[];
    const runs = p.inlines;
    expect(paragraphText(p)).toBe('Plain bold both red link');
    const both = runs.find((r) => r.type === 'text' && r.text === 'both') as TextRun;
    expect(both.props).toMatchObject({ b: true, i: true });
    const red = runs.find((r) => r.type === 'text' && r.text === 'red') as TextRun;
    expect(red.props).toMatchObject({ color: { val: 'FF0000' }, sz: 28 });
    const link = runs.find((r) => r.type === 'hyperlink');
    expect(link?.type === 'hyperlink' && link.url).toBe('https://a.test/');
  });

  it('handles Google Docs wrapper and Word clipboard HTML', () => {
    const gdocs = '<meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-abc"><p dir="ltr"><span style="font-weight:700">Bold</span><span style="font-weight:400"> normal</span></p></b>';
    const [g] = htmlToBlocks(doc, gdocs) as Paragraph[];
    expect(g.inlines.map((i) => (i as TextRun).props.b)).toEqual([true, false]);
    const word =
      '<html xmlns:o="urn:schemas-microsoft-com:office:office"><body><!--StartFragment-->' +
      '<p class=MsoListParagraph style="mso-list:l0 level1 lfo1"><span style="mso-list:Ignore">1.<span>&nbsp;&nbsp; </span></span>First<o:p></o:p></p>' +
      '<p class=MsoListParagraph style="mso-list:l0 level2 lfo1"><span style="mso-list:Ignore">a.<span> </span></span>Nested<o:p></o:p></p>' +
      '<p class=MsoNormal>After<o:p>&nbsp;</o:p></p><!--EndFragment--></body></html>';
    const ps = htmlToBlocks(doc, word) as Paragraph[];
    expect(ps.map((p) => paragraphText(p).trim())).toEqual(['First', 'Nested', 'After']);
    expect(ps[0].props.numPr?.ilvl).toBe(0);
    expect(ps[1].props.numPr?.ilvl).toBe(1);
    expect(getLevel(doc.numbering, ps[0].props.numPr!.numId!, 0)?.numFmt).toBe('decimal');
    expect(ps[2].props.numPr).toBeUndefined();
  });

  it('reads nested lists, tables with spans, line breaks and data images', () => {
    const html = '<ul><li>a<ul><li>b</li></ul></li></ul><table><tr><td colspan="2">wide</td></tr><tr><td rowspan="2">tall</td><td>x</td></tr><tr><td>y</td></tr></table>' +
      '<p>line<br>two</p><img src="data:image/png;base64,iVBORw0KGgo=" width="20" height="10">';
    const blocks = htmlToBlocks(doc, html);
    const ps = blocks.filter((b): b is Paragraph => b.type === 'p');
    expect(ps[0].props.numPr?.ilvl).toBe(0);
    expect(ps[1].props.numPr?.ilvl).toBe(1);
    const t = blocks.find((b): b is Table => b.type === 'tbl')!;
    expect(t.grid.length).toBe(2);
    expect(t.rows[0].cells[0].props.gridSpan).toBe(2);
    expect(t.rows[1].cells[0].props.vMerge).toBe('restart');
    expect(t.rows[2].cells[0].props.vMerge).toBe('continue');
    expect(paragraphText(t.rows[2].cells[1].blocks[0] as Paragraph)).toBe('y');
    const lb = ps.find((p) => paragraphText(p) === 'line\ntwo');
    expect(lb).toBeTruthy();
    const img = blocks.flatMap((b) => (b.type === 'p' ? b.inlines : [])).find((i) => i.type === 'image');
    expect(img?.type === 'image' && img.cx).toBe(20 * 9525);
  });

  it('plain text and colours', () => {
    const ps = textToBlocks('a\tb\r\nc');
    expect(ps.map((p) => paragraphText(p))).toEqual(['a\tb', 'c']);
    expect(cssColor('#abc')).toBe('AABBCC');
    expect(cssColor('rgba(0,0,0,0)')).toBeUndefined();
  });
});
