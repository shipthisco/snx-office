import { describe, expect, it } from 'vitest';
import { readDocx } from './read-docx';
import { fixture, pythonDocxOpens } from './test-util';
import { writeDocx } from './write-docx';
import { createEmptyDocument } from './empty';
import { parseXml } from '../../core/xml';
import { OpcPackage } from '../../core/zip';
import { paragraphText } from '../model/inlines';
import { paragraphs } from '../model/document';
import { insertText, splitParagraph, applyRunProps, insertImage, insertHyperlink, setParagraphProps, addHeaderFooter } from '../model/edit';
import { insertTable, insertRow, insertColumn } from '../model/table-edit';
import { ensureList } from '../model/numbering';
import type { DocxDocument, Paragraph } from '../model/types';


/** Model projection without volatile fields (ids, revisions). */
function project(doc: DocxDocument): unknown {
  const strip = (v: unknown): unknown => {
    if (Array.isArray(v)) return v.map(strip);
    if (v && typeof v === 'object') {
      const o: Record<string, unknown> = {};
      for (const [k, x] of Object.entries(v)) if (k !== 'id' && k !== 'rev' && x !== undefined) o[k] = strip(x);
      return o;
    }
    return v;
  };
  return {
    body: strip(doc.body.blocks),
    finalSection: strip(doc.finalSection),
    headers: [...doc.headerFooters.values()].map((h) => ({ id: h.id, kind: h.kind, blocks: strip(h.blocks) })),
    styles: strip([...doc.styles.styles.values()]),
    docDefaults: strip(doc.styles.docDefaults),
    numbering: strip({ a: [...doc.numbering.abstracts.values()], n: [...doc.numbering.nums.values()] }),
  };
}

function allXmlParses(bytes: Uint8Array): void {
  const pkg = OpcPackage.read(bytes);
  for (const p of pkg.paths()) if (/\.(xml|rels)$/.test(p)) expect(() => parseXml(pkg.text(p)!), p).not.toThrow();
}

describe('round trip', () => {
  for (const name of ['simple.docx', 'invoice.docx']) {
    it(`${name}: read → write(force) → read is deep-equal`, () => {
      const a = readDocx(fixture(name));
      const bytes = writeDocx(a, { force: true });
      allXmlParses(bytes);
      const b = readDocx(bytes);
      expect(project(b)).toEqual(project(a));
      // a second generation is byte-identical in document.xml
      const bytes2 = writeDocx(b, { force: true });
      expect(OpcPackage.read(bytes2).text('word/document.xml')).toBe(OpcPackage.read(bytes).text('word/document.xml'));
      expect(pythonDocxOpens(bytes, 'rt-' + name)).not.toBe('');
    });
  }

  it('unchanged documents keep their original parts byte for byte', () => {
    const src = fixture('invoice.docx');
    const a = readDocx(src);
    const out = OpcPackage.read(writeDocx(a));
    const orig = OpcPackage.read(src);
    for (const p of orig.paths()) expect(out.bytes(p), p).toEqual(orig.bytes(p));
  });

  it('keeps every part of the original package', () => {
    const a = readDocx(fixture('invoice.docx'));
    const out = OpcPackage.read(writeDocx(a, { force: true }));
    for (const p of a.pkg.paths()) expect(out.has(p), p).toBe(true);
    expect(out.text('word/stylesWithEffects.xml')).toBe(a.pkg.text('word/stylesWithEffects.xml'));
    expect(out.text('customXml/item1.xml')).toBe(a.pkg.text('customXml/item1.xml'));
  });

  it('edited invoice saves, reopens with the edits, and opens in python-docx', () => {
    const doc = readDocx(fixture('invoice.docx'));
    const ps = [...paragraphs(doc.body.blocks)];
    const title = ps[0];
    insertText(doc, { para: title.id, offset: 0 }, 'NEW ');
    const r = splitParagraph(doc, { para: title.id, offset: 4 });
    applyRunProps(doc, { para: r.caret!.para, offset: 0 }, { para: r.caret!.para, offset: 5 }, { i: true, color: { val: '00AA00' } });
    const last = ps[ps.length - 1];
    const t = insertTable(doc, { para: last.id, offset: 0 }, 2, 3);
    insertText(doc, t.caret!, 'cell <&> "quoted"');
    const tbl = doc.body.blocks.find((b) => b.type === 'tbl' && b.rows.length === 2)!;
    insertRow(doc, tbl.id, 1, 'below');
    insertColumn(doc, tbl.id, 2, 'right');
    const png = doc.pkg.bytes('word/media/image1.png')!;
    insertImage(doc, { para: last.id, offset: 0 }, { bytes: png, mime: 'image/png', cx: 914400, cy: 457200 });
    insertHyperlink(doc, { para: last.id, offset: 0 }, 'Shipthis', 'https://shipthis.co/');
    const numId = ensureList(doc.numbering, 'decimal');
    setParagraphProps(doc, [last.id], { numPr: { numId, ilvl: 0 } });

    const bytes = writeDocx(doc);
    allXmlParses(bytes);
    const re = readDocx(bytes);
    const rps = [...paragraphs(re.body.blocks)];
    expect(paragraphText(rps[0])).toBe('NEW ');
    expect(paragraphText(rps[1])).toBe('Commercial Invoice');
    expect(rps[1].props.styleId).toBe('Title');
    const italic = rps[1].inlines[0];
    expect(italic.type === 'text' && italic.props.i && italic.props.color?.val).toBe('00AA00');
    const newTbl = re.body.blocks.filter((b) => b.type === 'tbl');
    expect(newTbl.length).toBe(2);
    const nt = newTbl[1];
    expect(nt.type === 'tbl' && nt.rows.length).toBe(3);
    expect(nt.type === 'tbl' && nt.rows[0].cells.length).toBe(4);
    expect(nt.type === 'tbl' && nt.grid.length).toBe(4);
    expect(rps.some((p) => paragraphText(p) === 'cell <&> "quoted"')).toBe(true);
    const lastRe = re.body.blocks.filter((b): b is Paragraph => b.type === 'p').at(-1)!;
    const img = lastRe.inlines.find((i) => i.type === 'image');
    expect(img && img.type === 'image' && img.target).toMatch(/^word\/media\/image\d+\.png$/);
    expect(img && img.type === 'image' && img.target !== 'word/media/image1.png').toBe(true);
    const link = lastRe.inlines.find((i) => i.type === 'hyperlink');
    expect(link && link.type === 'hyperlink' && link.url).toBe('https://shipthis.co/');
    expect(lastRe.props.numPr?.numId).toBe(numId);
    expect(re.numbering.nums.get(numId)).toBeTruthy();
    expect(pythonDocxOpens(bytes, 'edited-invoice.docx')).toMatch(/^\d+ 2$/);
  });

  it('createEmptyDocument writes a valid document', () => {
    const doc = createEmptyDocument();
    const p = doc.body.blocks[0] as Paragraph;
    insertText(doc, { para: p.id, offset: 0 }, 'Hello');
    setParagraphProps(doc, [p.id], { styleId: 'Heading1' });
    const bytes = writeDocx(doc);
    allXmlParses(bytes);
    const re = readDocx(bytes);
    expect(paragraphText(re.body.blocks[0] as Paragraph)).toBe('Hello');
    expect(re.styles.styles.get('Heading1')?.pPr?.outlineLvl).toBe(0);
    expect(pythonDocxOpens(bytes, 'empty.docx')).toBe('1 0');
  });
});

describe('new header/footer parts', () => {
  it('adds a header and first-page footer that survive save and open in python-docx', () => {
    const doc = readDocx(fixture('simple.docx'));
    const h = addHeaderFooter(doc, 'header', 0);
    insertText(doc, h.caret!, 'My header');
    const f = addHeaderFooter(doc, 'footer', 0, 'first');
    insertText(doc, f.caret!, 'First footer');
    const bytes = writeDocx(doc);
    allXmlParses(bytes);
    const re = readDocx(bytes);
    const hp = re.finalSection.headers.default!;
    const fp = re.finalSection.footers.first!;
    expect(paragraphText(re.headerFooters.get(hp)!.blocks[0] as Paragraph)).toBe('My header');
    expect(paragraphText(re.headerFooters.get(fp)!.blocks[0] as Paragraph)).toBe('First footer');
    expect(re.finalSection.titlePg).toBe(true);
    const ct = OpcPackage.read(bytes).text('[Content_Types].xml')!;
    expect(ct).toContain(`PartName="/${hp}"`);
    expect(pythonDocxOpens(bytes, 'headers.docx')).toBe('2 0');
  });
});
