import { afterEach, describe, expect, it } from 'vitest';
import { createEmptyDocument } from './empty';
import { readDocx } from './read-docx';
import { writeDocx } from './write-docx';
import { FixedMeasurer } from '../layout';
import { DocxEditor } from '../editor';
import { insertText, paragraphs, paragraphText } from '../model';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:unknown"';

type Edit = (files: Map<string, string | null>) => void;

function pkgWith(body: string | null, edit?: Edit): Uint8Array {
  const pkg = createEmptyDocument().pkg;
  const files = new Map<string, string | null>();
  if (body !== null) files.set('word/document.xml', `<?xml version="1.0" encoding="UTF-8"?><w:document ${W}><w:body>${body}</w:body></w:document>`);
  edit?.(files);
  for (const [k, v] of files) {
    if (v === null) pkg.delete(k);
    else pkg.setText(k, v);
  }
  return pkg.write();
}

const addRels = (xml: string): Edit => (f) => {
  const pkg = createEmptyDocument().pkg;
  f.set('word/_rels/document.xml.rels', pkg.text('word/_rels/document.xml.rels')!.replace('</Relationships>', xml + '</Relationships>'));
};

const IMG_BROKEN =
  '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="x"/><a:graphic><a:graphicData>' +
  '<pic:pic><pic:blipFill><a:blip r:embed="rId404"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

const CASES: [string, Uint8Array][] = [
  ['no styles part', pkgWith('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Hi</w:t></w:r></w:p>', (f) => {
    f.set('word/styles.xml', null);
    f.set('word/_rels/document.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
  })],
  ['missing numbering definitions', pkgWith('<w:p><w:pPr><w:numPr><w:ilvl w:val="3"/><w:numId w:val="7"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>')],
  ['numbering level out of range', pkgWith('<w:p><w:pPr><w:numPr><w:ilvl w:val="12"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>Deep</w:t></w:r></w:p>', (f) => {
    f.set('word/numbering.xml', `<?xml version="1.0"?><w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2.%9"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="99"/></w:num></w:numbering>`);
    addRels('<Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>')(f);
  })],
  ['style basedOn cycle and unknown style', pkgWith('<w:p><w:pPr><w:pStyle w:val="A"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Nope"/></w:rPr><w:t>Loop</w:t></w:r></w:p>', (f) => {
    const st = createEmptyDocument().pkg.text('word/styles.xml')!;
    f.set('word/styles.xml', st.replace('</w:styles>', '<w:style w:type="paragraph" w:styleId="A"><w:basedOn w:val="B"/></w:style><w:style w:type="paragraph" w:styleId="B"><w:basedOn w:val="A"/></w:style></w:styles>'));
  })],
  ['unknown elements everywhere', pkgWith('<x:block><w:p><w:r><w:t>inside</w:t></w:r></w:p></x:block><w:p><x:inline a="1"/><w:r><x:runkid/><w:t>Text</w:t></w:r></w:p><w:bogus/><w:p/>')],
  ['empty body without sectPr', pkgWith('')],
  ['no body element', pkgWith('', (f) => f.set('word/document.xml', `<?xml version="1.0"?><w:document ${W}></w:document>`))],
  ['ragged table without grid', pkgWith('<w:tbl><w:tr><w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:gridSpan w:val="9"/><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr><w:tr><w:tc></w:tc></w:tr><w:tr></w:tr></w:tbl>')],
  ['broken image relationship', pkgWith(IMG_BROKEN)],
  ['header relationship to a missing part', pkgWith('<w:p><w:r><w:t>Body</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rId77"/><w:pgSz w:w="0" w:h="0"/></w:sectPr>',
    addRels('<Relationship Id="rId77" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header9.xml"/>'))],
  ['malformed comments and footnotes parts', pkgWith('<w:p><w:r><w:footnoteReference w:id="5"/></w:r><w:commentRangeStart w:id="3"/><w:r><w:t>x</w:t></w:r></w:p>', (f) => {
    f.set('word/comments.xml', '<w:comments><w:comment w:id="1"><w:p><w:r><w:t>unclosed');
    f.set('word/footnotes.xml', `<?xml version="1.0"?><w:footnotes ${W}><w:footnote w:id="9"><w:p><w:r><w:t>orphan</w:t></w:r></w:p></w:footnote></w:footnotes>`);
    addRels('<Relationship Id="rId60" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' +
      '<Relationship Id="rId61" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>')(f);
  })],
  ['huge and zero font sizes', pkgWith('<w:p><w:r><w:rPr><w:sz w:val="3276"/></w:rPr><w:t>Big</w:t></w:r><w:r><w:rPr><w:sz w:val="0"/></w:rPr><w:t>zero</w:t></w:r></w:p><w:p><w:pPr><w:spacing w:line="0" w:lineRule="exact"/><w:ind w:left="99999"/></w:pPr><w:r><w:t>squeezed</w:t></w:r></w:p>')],
];

afterEach(() => {
  document.body.replaceChildren();
});

describe('robustness: unusual and malformed documents', () => {
  for (const [name, bytes] of CASES) {
    it(`opens, edits and saves: ${name}`, async () => {
      const host = document.createElement('div');
      document.body.append(host);
      const ed = new DocxEditor(host, { measurer: new FixedMeasurer(0.5) });
      const errors: string[] = [];
      ed.on('error', (e) => errors.push(e.message));
      if (name === 'no body element') {
        await expect(ed.load(bytes)).rejects.toThrow(/Not a Word document/);
        expect(errors.length).toBe(1);
        ed.destroy();
        return;
      }
      await ed.load(bytes);
      ed.engine!.layoutAll();
      expect(ed.engine!.pages.length).toBeGreaterThan(0);
      const first = [...paragraphs(ed.doc!.body.blocks)][0];
      ed.setSelection({ para: first.id, offset: 0 });
      ed.input.ta.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: 'Z', bubbles: true, cancelable: true }));
      ed.engine!.layoutAll();
      expect(paragraphText(first).startsWith('Z')).toBe(true);
      const re = readDocx(await ed.save());
      expect(paragraphText([...paragraphs(re.body.blocks)][0]).startsWith('Z')).toBe(true);
      ed.destroy();
    });
  }

  it('keeps unknown elements when the edited document is saved', () => {
    const doc = readDocx(CASES.find((c) => c[0] === 'unknown elements everywhere')![1]);
    const p = [...paragraphs(doc.body.blocks)][1];
    insertText(doc, { para: p.id, offset: 0 }, 'edited ');
    const xml = readDocx(writeDocx(doc)).pkg.text('word/document.xml')!;
    expect(xml).toContain('edited');
    expect(xml).toContain('<x:block>');
    expect(xml).toContain('<x:inline a="1"/>');
  });
});
