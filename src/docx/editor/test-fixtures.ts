/** Test-only: a .docx with comments (and a reply), footnotes, tracked changes, headings and a TOC field. */
import { createEmptyDocument } from '../io';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"';
const HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.';

const D = 'w:author="Reviewer" w:date="2026-11-02T10:00:00Z"';
const filler = (n: number): string =>
  Array.from({ length: n }, (_, i) => `<w:p><w:r><w:t>Filler paragraph ${i + 1} with enough words to take a full line of text in the body of the page.</w:t></w:r></w:p>`).join('');

export function reviewDocx(): Uint8Array {
  const pkg = createEmptyDocument().pkg;
  const body =
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Contents</w:t></w:r></w:p>' +
    // TOC: a complex field spanning paragraphs; its cached result must render.
    '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>Introduction</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>1</w:t></w:r></w:p>' +
    '<w:p><w:hyperlink w:anchor="_Toc2" w:history="1"><w:r><w:t>Terms</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>2</w:t></w:r></w:hyperlink><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
    '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Introduction</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t xml:space="preserve">The </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t>carrier</w:t></w:r><w:commentRangeEnd w:id="0"/>' +
    '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r>' +
    '<w:r><w:t xml:space="preserve"> ships goods</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>' +
    `<w:ins w:id="10" ${D}><w:r><w:t>quickly</w:t></w:r></w:ins>` +
    `<w:del w:id="11" ${D}><w:r><w:delText>slowly</w:delText></w:r></w:del>` +
    `<w:r><w:rPr><w:b/><w:rPrChange w:id="12" ${D}><w:rPr/></w:rPrChange></w:rPr><w:t xml:space="preserve"> today.</w:t></w:r></w:p>` +
    '<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:bookmarkStart w:id="5" w:name="_Toc2"/><w:r><w:t>Terms</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>' +
    '<w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Payment within 30 days</w:t></w:r><w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r>' +
    '<w:r><w:footnoteReference w:id="2"/></w:r></w:p>' +
    filler(40);
  pkg.setText(
    'word/document.xml',
    HDR + `<w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`
  );
  pkg.setText(
    'word/comments.xml',
    HDR + `<w:comments ${W}>` +
      `<w:comment w:id="0" w:author="Ana Ops" w:initials="AO" w:date="2026-11-01T09:00:00Z"><w:p w14:paraId="0A000001"><w:r><w:t>Which carrier? Name it.</w:t></w:r></w:p></w:comment>` +
      `<w:comment w:id="1" w:author="Ben Finance" w:date="2026-11-01T09:30:00Z"><w:p w14:paraId="0A000002"><w:r><w:t>Should be 45 days.</w:t></w:r></w:p></w:comment>` +
      `<w:comment w:id="2" w:author="Ana Ops" w:date="2026-11-01T10:00:00Z"><w:p w14:paraId="0A000003"><w:r><w:t>Agreed.</w:t></w:r></w:p></w:comment>` +
      `</w:comments>`
  );
  pkg.setText(
    'word/commentsExtended.xml',
    HDR + '<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"><w15:commentEx w15:paraId="0A000001" w15:done="0"/>' +
      '<w15:commentEx w15:paraId="0A000002" w15:done="0"/><w15:commentEx w15:paraId="0A000003" w15:paraIdParent="0A000002" w15:done="0"/></w15:commentsEx>'
  );
  pkg.setText(
    'word/footnotes.xml',
    HDR + `<w:footnotes ${W}>` +
      '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
      '<w:footnote w:id="1"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> Incoterms 2020 apply.</w:t></w:r></w:p></w:footnote>' +
      '<w:footnote w:id="2"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> From the invoice date.</w:t></w:r></w:p></w:footnote>' +
      '</w:footnotes>'
  );
  const rels = pkg.text('word/_rels/document.xml.rels')!;
  pkg.setText(
    'word/_rels/document.xml.rels',
    rels.replace(
      '</Relationships>',
      `<Relationship Id="rId90" Type="${REL}comments" Target="comments.xml"/>` +
        `<Relationship Id="rId91" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>` +
        `<Relationship Id="rId92" Type="${REL}footnotes" Target="footnotes.xml"/></Relationships>`
    )
  );
  const ct = pkg.text('[Content_Types].xml')!;
  pkg.setText(
    '[Content_Types].xml',
    ct.replace(
      '</Types>',
      `<Override PartName="/word/comments.xml" ContentType="${CT}comments+xml"/>` +
        `<Override PartName="/word/commentsExtended.xml" ContentType="${CT}commentsExtended+xml"/>` +
        `<Override PartName="/word/footnotes.xml" ContentType="${CT}footnotes+xml"/></Types>`
    )
  );
  return pkg.write();
}
