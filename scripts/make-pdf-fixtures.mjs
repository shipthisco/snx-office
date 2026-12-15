// Generates PDF fixtures with pdf-lib: a multi-page text PDF with an outline-free layout,
// a fillable form, and a 300-page PDF for performance checks.
import { PDFDocument, StandardFonts, rgb } from 'pdf-lib';
import { writeFileSync } from 'node:fs';

async function textPdf(pages, name) {
  const doc = await PDFDocument.create();
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const bold = await doc.embedFont(StandardFonts.HelveticaBold);
  for (let p = 0; p < pages; p++) {
    const page = doc.addPage([595, 842]);
    page.drawText(`Bill of Lading — page ${p + 1}`, { x: 50, y: 790, size: 20, font: bold, color: rgb(0.1, 0.2, 0.5) });
    for (let l = 0; l < 40; l++) {
      page.drawText(`Line ${l + 1}: container MSKU${100000 + p * 40 + l} sealed, gross weight ${1000 + l * 13} kg, searchable text.`, { x: 50, y: 750 - l * 17, size: 10, font });
    }
    page.drawRectangle({ x: 50, y: 40, width: 495, height: 20, color: rgb(0.9, 0.93, 1) });
  }
  writeFileSync(`fixtures/${name}`, await doc.save());
}

async function formPdf() {
  const doc = await PDFDocument.create();
  const page = doc.addPage([595, 842]);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const form = doc.getForm();
  page.drawText('Shipper declaration', { x: 50, y: 790, size: 18, font });
  page.drawText('Shipper name', { x: 50, y: 740, size: 11, font });
  form.createTextField('shipper.name').addToPage(page, { x: 180, y: 732, width: 300, height: 22 });
  page.drawText('Dangerous goods', { x: 50, y: 700, size: 11, font });
  form.createCheckBox('dg').addToPage(page, { x: 180, y: 696, width: 16, height: 16 });
  page.drawText('Mode', { x: 50, y: 660, size: 11, font });
  const dd = form.createDropdown('mode');
  dd.addOptions(['Sea', 'Air', 'Road']);
  dd.addToPage(page, { x: 180, y: 652, width: 150, height: 22 });
  writeFileSync('fixtures/form.pdf', await doc.save());
}

await textPdf(3, 'bill-of-lading.pdf');
await textPdf(300, 'big.pdf');
await formPdf();
console.log('ok');
