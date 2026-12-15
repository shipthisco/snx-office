/** Small .docx documents for the docx e2e tests: fixtures/simple.docx with document.xml replaced. */
import type { Page } from '@playwright/test';

/* Built in the page (the e2e tsconfig has no Node types): fflate from the dev server, simple.docx from the demo. */
const W =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

const esc = (s: string): string => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
export const P = (t: string, ppr = '', rpr = ''): string =>
  `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(t)}</w:t></w:r></w:p>`;
export const SECT = (w: number, h: number, orient = ''): string =>
  `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}"${orient ? ` w:orient="${orient}"` : ''}/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;

export const LOGO_REL = '<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>';

/** Opens a generated .docx (body XML replacing simple.docx's) through the host element; optional red PNG logo. */
export async function openGenerated(page: Page, name: string, body: string, logo = false): Promise<void> {
  await page.evaluate(
    async ({ name, body, logo, W, LOGO_REL }) => {
      const sel = document.querySelector('[data-testid=fixture-select]') as HTMLSelectElement;
      const url = [...sel.options].find((o) => o.textContent === 'simple.docx')!.value;
      const fflate = await import('/node_modules/fflate/esm/browser.js' as string);
      const files = fflate.unzipSync(new Uint8Array(await (await fetch(url)).arrayBuffer())) as Record<string, Uint8Array>;
      files['word/document.xml'] = fflate.strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${W}><w:body>${body}</w:body></w:document>`);
      if (logo) {
        const rels = fflate.strFromU8(files['word/_rels/document.xml.rels']).replace('</Relationships>', LOGO_REL + '</Relationships>');
        files['word/_rels/document.xml.rels'] = fflate.strToU8(rels);
        let ct = fflate.strFromU8(files['[Content_Types].xml']);
        if (!ct.includes('Extension="png"')) ct = ct.replace(/(<Types[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>');
        files['[Content_Types].xml'] = fflate.strToU8(ct);
        const c = document.createElement('canvas');
        c.width = 40;
        c.height = 20;
        const ctx = c.getContext('2d')!;
        ctx.fillStyle = '#dc2828';
        ctx.fillRect(0, 0, 40, 20);
        const blob = await new Promise<Blob>((r) => c.toBlob((b) => r(b!), 'image/png'));
        files['word/media/logo.png'] = new Uint8Array(await blob.arrayBuffer());
      }
      const bytes = fflate.zipSync(files) as Uint8Array;
      const host = (window as unknown as { snxHost: HTMLElement & { data: ArrayBuffer } }).snxHost;
      await new Promise<void>((resolve) => {
        host.addEventListener('snx-ready', () => requestAnimationFrame(() => requestAnimationFrame(() => resolve())), { once: true });
        host.setAttribute('file-name', name);
        host.data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
      });
    },
    { name, body, logo, W, LOGO_REL }
  );
}

/** Body: a paragraph whose logo (rIdImg1) is anchored at the right margin with square wrapping. */
export function anchorBody(): string {
  const cx = 1828800;
  const cy = 914400;
  const drawing =
    `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Logo"/><wp:cNvGraphicFramePr/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  const text = 'Invoice text that wraps around the floating logo on the right side of the page. '.repeat(6);
  return `<w:p>${drawing}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>` + P('Second paragraph. ' + 'more words '.repeat(30)) + SECT(12240, 15840);
}

export const AR = 'هذا نص عربي طويل يحتوي على رقم 123 وكلمة English في الوسط ';

export function rtlBody(): string {
  return (
    P('Left to right paragraph first.') + `<w:p><w:pPr><w:bidi/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${AR.repeat(4)}</w:t></w:r></w:p>` + SECT(12240, 15840)
  );
}

/** Six portrait pages, then a landscape section of two pages. */
export function mixedBody(): string {
  let b = '';
  for (let i = 0; i < 6; i++) b += P(`Portrait page ${i + 1} paragraph. ` + 'lorem ipsum dolor '.repeat(20), i > 0 ? '<w:pageBreakBefore/>' : '');
  b += `<w:p><w:pPr>${SECT(12240, 15840)}</w:pPr></w:p>`;
  b += P('Landscape page one. ' + 'wide text '.repeat(40)) + P('Landscape second page', '<w:pageBreakBefore/>');
  return b + SECT(15840, 12240, 'landscape');
}

export function manyParagraphsBody(n: number): string {
  let b = '';
  for (let i = 0; i < n; i++) b += P(`p${i} line of text`);
  return b + SECT(12240, 15840);
}

export function bigTableBody(rows: number): string {
  let r = '';
  for (let i = 0; i < rows; i++) r += '<w:tr>' + Array.from({ length: 6 }, (_, c) => `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${P(`r${i}c${c}`)}</w:tc>`).join('') + '</w:tr>';
  const borders = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((k) => `<w:${k} w:val="single" w:sz="4"/>`).join('') + '</w:tblBorders>';
  return (
    `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/>${borders}</w:tblPr><w:tblGrid>${'<w:gridCol w:w="1500"/>'.repeat(6)}</w:tblGrid>${r}</w:tbl>` + P('after') + SECT(12240, 15840)
  );
}
