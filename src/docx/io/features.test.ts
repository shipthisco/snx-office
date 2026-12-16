import { describe, expect, it } from 'vitest';
import { OpcPackage } from '../../core/zip';
import { parseXml } from '../../core/xml';
import { createEmptyDocument } from './empty';
import { readDocx } from './read-docx';
import { writeDocx } from './write-docx';
import { docToHtml } from './html-export';
import { pythonDocxOpens } from './test-util';
import { paragraphText, plainText } from '../model/inlines';
import { sections, paragraphs } from '../model/document';
import { applyRunProps, insertText } from '../model/edit';
import type { DocxDocument, FieldInline, Paragraph, Table } from '../model/types';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A package whose document.xml body is `body` (root declares w: and r:, plus `extraNs`). */
function docWithBody(body: string, opts: { prefix?: string } = {}): Uint8Array {
  const pkg = createEmptyDocument().pkg;
  const p = opts.prefix ?? 'w';
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<${p}:document xmlns:${p}="${W}" xmlns:r="${R}" ` +
    `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">` +
    `<${p}:body>${body}</${p}:body></${p}:document>`;
  pkg.setText('word/document.xml', xml);
  return pkg.write();
}

const SECT = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

const BODY =
  // complex field fully inside a paragraph, a simple field and a bookmark
  '<w:p><w:bookmarkStart w:id="0" w:name="here"/><w:r><w:t xml:space="preserve">Page </w:t></w:r>' +
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>3</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>' +
  '<w:r><w:t xml:space="preserve"> of </w:t></w:r><w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple><w:bookmarkEnd w:id="0"/></w:p>' +
  // tracked changes, a symbol, proofing marks and an unknown run child
  '<w:p><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>' +
  '<w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del>' +
  '<w:proofErr w:type="spellStart"/><w:r><w:sym w:font="Wingdings" w:char="F0FC"/></w:r><w:proofErr w:type="spellEnd"/>' +
  '<w:r><w:footnoteReference w:id="1"/></w:r></w:p>' +
  // field spanning paragraphs (TOC-like): markers stay raw, result text stays visible
  '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>Entry one</w:t></w:r></w:p>' +
  '<w:p><w:r><w:t>Entry two</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
  // block content control
  '<w:sdt><w:sdtPr><w:alias w:val="Box"/><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>in sdt</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
  // unknown pPr children (framePr, suppressAutoHyphens) must be written back in schema order; section break in pPr
  '<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:framePr w:w="2000" w:hSpace="180" w:wrap="around"/><w:suppressAutoHyphens/><w:jc w:val="center"/>' +
  '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/><w:cols w:num="2" w:space="360"/><w:titlePg/></w:sectPr></w:pPr>' +
  '<w:r><w:rPr><w:b/><w:emboss/><w:color w:val="FF0000"/><w:effect w:val="blinkBackground"/></w:rPr><w:t>landscape</w:t></w:r></w:p>' +
  // table with gridSpan, vMerge, tblPrEx and a nested table
  '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  '<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>span</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>tall</w:t></w:r></w:p></w:tc></w:tr>' +
  '<w:tr><w:tblPrEx><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPrEx><w:tc><w:p/></w:tc><w:tc>' +
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>nested</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:tc>' +
  '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>' +
  '<w:p><w:r><w:t>end</w:t></w:r></w:p>' +
  SECT;

function strip(v: unknown): unknown {
  if (Array.isArray(v)) return v.map(strip);
  if (v && typeof v === 'object') {
    const o: Record<string, unknown> = {};
    for (const [k, x] of Object.entries(v)) if (k !== 'id' && k !== 'rev' && x !== undefined) o[k] = strip(x);
    return o;
  }
  return v;
}

function check(doc: DocxDocument): void {
  const ps = [...paragraphs(doc.body.blocks)];
  // fields
  const f = ps[0].inlines.filter((i): i is FieldInline => i.type === 'field');
  expect(f.map((x) => [x.instr, x.simple, plainText(x.result)])).toEqual([['PAGE', false, '3'], ['NUMPAGES', true, '9']]);
  expect(paragraphText(ps[0])).toBe('Page \uFFFC of \uFFFC');
  expect(ps[0].inlines[0]).toMatchObject({ type: 'bookmarkStart', name: 'here' });
  // revisions, sym
  const wraps = ps[1].inlines.filter((i) => i.type === 'wrap');
  expect(wraps.map((w) => w.type === 'wrap' && w.tag)).toEqual(['w:ins', 'w:del']);
  expect(plainText(ps[1].inlines)).toBe('added✓1'); // '1' = the footnote reference mark
  // cross-paragraph field: result visible
  expect(paragraphText(ps[2])).toBe('Entry one');
  expect(paragraphText(ps[3])).toBe('Entry two');
  // sdt block
  expect(doc.body.blocks[4].type).toBe('wrap');
  expect(paragraphText(ps[4])).toBe('in sdt');
  // sections
  const spans = sections(doc);
  expect(spans.length).toBe(2);
  expect(spans[0].section).toMatchObject({ pgSz: { w: 15840, h: 12240, orient: 'landscape' }, cols: { num: 2, space: 360 }, titlePg: true });
  expect(spans[0].end).toBe(5);
  expect(ps[5].props.extras?.map((e) => e.name)).toEqual(['w:framePr', 'w:suppressAutoHyphens']);
  // table
  const t = doc.body.blocks[6] as Table;
  expect(t.props.w).toEqual({ w: 5000, type: 'pct' });
  expect(t.rows[0].props.header).toBe(true);
  expect(t.rows[0].cells[0].props.gridSpan).toBe(2);
  expect(t.rows[0].cells[1].props.vMerge).toBe('restart');
  expect(t.rows[1].cells[2].props.vMerge).toBe('continue');
  expect(t.rows[1].tblPrEx).toContain('tblBorders');
  expect(t.rows[1].cells[1].blocks[0].type).toBe('tbl');
}

describe('OOXML features', () => {
  it('reads fields, revisions, content controls, sections, merged cells and nested tables', () => {
    check(readDocx(docWithBody(BODY)));
  });

  it('round-trips them losslessly and writes schema-valid ordering', () => {
    const a = readDocx(docWithBody(BODY));
    const bytes = writeDocx(a, { force: true });
    const xml = OpcPackage.read(bytes).text('word/document.xml')!;
    expect(() => parseXml(xml)).not.toThrow();
    const b = readDocx(bytes);
    check(b);
    expect(strip(b.body.blocks)).toEqual(strip(a.body.blocks));
    // pPr children in schema order: pStyle, framePr, suppressAutoHyphens, jc, sectPr
    const ppr = /<w:pPr><w:pStyle w:val="Heading1"\/>(.*?)<\/w:pPr>/.exec(xml)![1];
    const order = [...ppr.matchAll(/<w:(\w+)/g)].map((m) => m[1]).filter((n) => ['framePr', 'suppressAutoHyphens', 'jc', 'sectPr'].includes(n));
    expect(order).toEqual(['framePr', 'suppressAutoHyphens', 'jc', 'sectPr']);
    // rPr: b, emboss, color, effect in schema order
    expect(xml).toContain('<w:rPr><w:b/><w:emboss/><w:color w:val="FF0000"/><w:effect w:val="blinkBackground"/></w:rPr>');
    // deleted text stays delText inside w:del
    expect(xml).toMatch(/<w:del [^>]*><w:r><w:delText>removed<\/w:delText><\/w:r><\/w:del>/);
    expect(pythonDocxOpens(bytes, 'features.docx')).not.toBe('');
  });

  it('accepts a non-standard namespace prefix and writes valid XML after edits', () => {
    const body = '<x:p><x:r><x:rPr><x:b/></x:rPr><x:t>Prefixed</x:t></x:r></x:p>' + SECT.replace(/w:/g, 'x:');
    const doc = readDocx(docWithBody(body, { prefix: 'x' }));
    const p = doc.body.blocks[0] as Paragraph;
    expect(paragraphText(p)).toBe('Prefixed');
    expect(p.inlines[0].type === 'text' && p.inlines[0].props.b).toBe(true);
    insertText(doc, { para: p.id, offset: 8 }, '!');
    applyRunProps(doc, { para: p.id, offset: 0 }, { para: p.id, offset: 3 }, { i: true });
    const bytes = writeDocx(doc);
    const xml = OpcPackage.read(bytes).text('word/document.xml')!;
    expect(() => parseXml(xml)).not.toThrow();
    expect(xml).toContain(`xmlns:w="${W}"`);
    const re = readDocx(bytes);
    expect(paragraphText(re.body.blocks[0] as Paragraph)).toBe('Prefixed!');
  });

  it('keeps a non-breaking and a soft hyphen as Word wrote them when the paragraph is edited', () => {
    const body = '<w:p><w:r><w:t>Non</w:t><w:noBreakHyphen/><w:t xml:space="preserve">Performance and co</w:t><w:softHyphen/><w:t>operate</w:t></w:r></w:p>' + SECT;
    const doc = readDocx(docWithBody(body));
    const p = doc.body.blocks[0] as Paragraph;
    expect(paragraphText(p)).toBe('Non\u2011Performance and co\u00ADoperate');
    insertText(doc, { para: p.id, offset: paragraphText(p).length }, '!');
    const bytes = writeDocx(doc);
    const xml = OpcPackage.read(bytes).text('word/document.xml')!;
    expect(xml).toMatch(/Non<\/w:t><\/w:r><w:r><w:noBreakHyphen\/><\/w:r><w:r><w:t[^>]*>Performance and co<\/w:t><\/w:r><w:r><w:softHyphen\/><\/w:r><w:r><w:t>operate!</);
    expect(paragraphText(readDocx(bytes).body.blocks[0] as Paragraph)).toBe('Non\u2011Performance and co\u00ADoperate!');
  });

  it('exports a hyphen element to HTML with its run formatting, and not at all from a hidden run', () => {
    const body = '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Non</w:t><w:noBreakHyphen/><w:t>Performance</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:softHyphen/></w:r></w:p>' + SECT;
    const html = docToHtml(readDocx(docWithBody(body)));
    expect(html).toMatch(/<span style="[^"]*font-weight:bold[^"]*">\u2011<\/span>/);
    expect(html).not.toContain('\u00AD');
  });
});
