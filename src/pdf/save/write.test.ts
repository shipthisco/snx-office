// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { PDFDocument, PDFName, PDFArray, StandardFonts } from 'pdf-lib';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { buildPdf, type SaveInput } from './write';
import { normalize, type Annot } from '../annots/model';
import { importPageAnnots, type PdfjsAnnot } from '../annots/import';
import { fixture } from './test-util';


function annot(p: Partial<Annot> & Pick<Annot, 'kind'>): Annot {
  return normalize({
    id: 'snx-' + p.kind,
    page: 0,
    rect: [100, 100, 200, 150],
    color: '#ff0000',
    opacity: 1,
    width: 2,
    author: 'Tester',
    created: '2026-12-15T10:00:00.000Z',
    modified: '2026-12-15T10:00:00.000Z',
    contents: '',
    ...p,
  });
}

async function pdfjsAnnots(bytes: Uint8Array, page = 1): Promise<PdfjsAnnot[]> {
  const task = getDocument({ data: bytes.slice(), verbosity: 0 });
  const doc = await task.promise;
  const pg = await doc.getPage(page);
  const list = (await pg.getAnnotations()) as PdfjsAnnot[];
  await task.destroy();
  return list;
}

const base = (original: Uint8Array): SaveInput => ({ original, sources: [], pages: null, annots: [], removed: [], fields: [] });

describe('buildPdf (save round trip)', () => {
  it('writes annotations and form values into form.pdf, readable by pdf-lib and pdf.js', async () => {
    const input = base(fixture('form.pdf'));
    input.annots = [
      annot({ kind: 'highlight', color: '#ffd400', opacity: 0.45, quads: [[72, 600, 200, 612], [72, 585, 150, 597]] }),
      annot({ kind: 'ink', paths: [[300, 300, 320, 320, 340, 310, 360, 330]] }),
      annot({ kind: 'note', rect: [500, 700, 520, 720], contents: 'Check the consignee', color: '#f5c400' }),
      annot({ kind: 'freetext', rect: [72, 400, 272, 440], contents: 'Hello free text', fontSize: 14, color: '#1d4ed8' }),
      annot({ kind: 'rect', rect: [80, 200, 180, 260] }),
      annot({ kind: 'ellipse', rect: [200, 200, 300, 260], fill: '#00ff00' }),
      annot({ kind: 'arrow', line: [320, 200, 420, 260] }),
      annot({ kind: 'stamp', rect: [400, 450, 540, 490], label: 'APPROVED', color: '#16a34a' }),
      annot({ kind: 'underline', quads: [[72, 560, 160, 572]] }),
      annot({ kind: 'strikeout', quads: [[72, 540, 160, 552]] }),
    ];
    input.fields = [
      { name: 'shipper.name', type: 'text', value: 'ACME Shipping Ltd' },
      { name: 'dg', type: 'checkbox', value: 'Yes' },
      { name: 'mode', type: 'combo', value: ['Air'] },
    ];
    const { bytes, warnings } = await buildPdf(input);
    expect(warnings).toEqual([]);

    // pdf-lib view
    const doc = await PDFDocument.load(bytes);
    const form = doc.getForm();
    expect(form.getTextField('shipper.name').getText()).toBe('ACME Shipping Ltd');
    expect(form.getCheckBox('dg').isChecked()).toBe(true);
    expect(form.getDropdown('mode').getSelected()).toEqual(['Air']);
    const annots = doc.getPage(0).node.Annots()!;
    expect(annots.size()).toBe(3 + input.annots.length);

    // pdf.js view (what Chrome/Firefox use)
    const list = await pdfjsAnnots(bytes);
    const subtypes = list.map((a) => a.subtype).sort();
    expect(subtypes).toEqual(
      ['Circle', 'FreeText', 'Highlight', 'Ink', 'Line', 'Square', 'Stamp', 'StrikeOut', 'Text', 'Underline', 'Widget', 'Widget', 'Widget'].sort()
    );
    const hl = list.find((a) => a.subtype === 'Highlight')!;
    expect(Array.from(hl.quadPoints!).length).toBe(16);
    expect(hl.titleObj?.str).toBe('Tester');
    const note = list.find((a) => a.subtype === 'Text')!;
    expect(note.contentsObj?.str).toBe('Check the consignee');
    const ink = list.find((a) => a.subtype === 'Ink')!;
    expect(Array.from(ink.inkLists![0]).slice(0, 2)).toEqual([300, 300]);
    const widgets = list.filter((a) => a.subtype === 'Widget');
    expect(widgets.find((w) => w.fieldName === 'shipper.name')?.fieldValue).toBe('ACME Shipping Ltd');
    expect(widgets.find((w) => w.fieldName === 'dg')?.fieldValue).toBe('Yes');
    // Every written annotation carries an appearance stream.
    for (const a of list) expect((a as { hasAppearance?: boolean }).hasAppearance).toBe(true);

    // Re-import into our model: geometry survives.
    const back = importPageAnnots(list, 0);
    expect(back.find((a) => a.kind === 'highlight')!.quads).toHaveLength(2);
    expect(back.find((a) => a.kind === 'arrow')).toBeTruthy();
    expect(back.find((a) => a.kind === 'freetext')!.contents).toBe('Hello free text');
  });

  it('removes an original annotation (and its popup) by pdf.js id', async () => {
    const first = await buildPdf({ ...base(fixture('form.pdf')), annots: [annot({ kind: 'rect' }), annot({ kind: 'note', id: 'n1', rect: [10, 10, 30, 30] })] });
    const list = await pdfjsAnnots(first.bytes);
    const sq = list.find((a) => a.subtype === 'Square')!;
    const second = await buildPdf({ ...base(first.bytes), removed: [{ sourceId: sq.id!, page: 0 }] });
    const after = await pdfjsAnnots(second.bytes);
    expect(after.some((a) => a.subtype === 'Square')).toBe(false);
    expect(after.some((a) => a.subtype === 'Text')).toBe(true);
  });

  it('applies page operations: reorder, delete, rotate, blank insert and merge', async () => {
    const mk = async (sizes: [number, number][]) => {
      const d = await PDFDocument.create();
      for (const s of sizes) d.addPage(s);
      return d.save();
    };
    const original = await mk([
      [100, 100],
      [200, 200],
      [300, 300],
    ]);
    const other = await mk([[400, 400]]);
    const { bytes } = await buildPdf({
      ...base(original),
      sources: [{ id: 7, bytes: other }],
      pages: [
        { key: 2, src: 0, index: 2, rotate: 90 },
        { key: 0, src: 0, index: 0, rotate: 0 },
        { key: 50, src: -1, index: 0, rotate: 0, blank: { w: 612, h: 792 } },
        { key: 60, src: 7, index: 0, rotate: 0 },
      ],
      annots: [annot({ kind: 'rect', page: 60, rect: [10, 10, 50, 50] })],
    });
    const doc = await PDFDocument.load(bytes);
    expect(doc.getPageCount()).toBe(4);
    expect(doc.getPages().map((p) => p.getWidth())).toEqual([300, 100, 612, 400]);
    expect(doc.getPage(0).getRotation().angle).toBe(90);
    expect(doc.getPage(3).node.Annots()?.size()).toBe(1);
  });

  it('keeps the form fields of a merged file fillable', async () => {
    const d = await PDFDocument.create();
    d.addPage([200, 200]);
    const { bytes } = await buildPdf({
      ...base(await d.save()),
      sources: [{ id: 3, bytes: fixture('form.pdf') }],
      pages: [
        { key: 0, src: 0, index: 0, rotate: 0 },
        { key: 9, src: 3, index: 0, rotate: 0 },
      ],
    });
    const form = (await PDFDocument.load(bytes)).getForm();
    expect(form.getFields().map((f) => f.getName()).sort()).toEqual(['dg', 'mode', 'shipper.name']);
  });

  it('fills radio groups and list boxes', async () => {
    const d = await PDFDocument.create();
    const page = d.addPage([400, 400]);
    const form = d.getForm();
    const radio = form.createRadioGroup('incoterm');
    radio.addOptionToPage('FOB', page, { x: 10, y: 10, width: 15, height: 15 });
    radio.addOptionToPage('CIF', page, { x: 40, y: 10, width: 15, height: 15 });
    const list = form.createOptionList('ports');
    list.addOptions(['Rotterdam', 'Hamburg', 'Antwerp']);
    list.enableMultiselect();
    list.addToPage(page, { x: 10, y: 100, width: 150, height: 60 });
    form.updateFieldAppearances(await d.embedFont(StandardFonts.Helvetica));
    const bytes = await d.save();
    const out = await buildPdf({
      ...base(bytes),
      fields: [
        { name: 'incoterm', type: 'radio', value: 'CIF' },
        { name: 'ports', type: 'list', value: ['Hamburg', 'Antwerp'] },
      ],
    });
    expect(out.warnings).toEqual([]);
    const back = (await PDFDocument.load(out.bytes)).getForm();
    expect(back.getRadioGroup('incoterm').getSelected()).toBe('CIF');
    expect(back.getOptionList('ports').getSelected()).toEqual(['Hamburg', 'Antwerp']);
  });

  it('flattens annotations and fields into page content', async () => {
    const { bytes } = await buildPdf({
      ...base(fixture('form.pdf')),
      annots: [annot({ kind: 'ink', paths: [[10, 10, 50, 50]] })],
      fields: [{ name: 'shipper.name', type: 'text', value: 'Flat Co' }],
      flatten: true,
    });
    const doc = await PDFDocument.load(bytes);
    const annots = doc.getPage(0).node.lookupMaybe(PDFName.of('Annots'), PDFArray);
    expect(annots?.size() ?? 0).toBe(0);
    const list = await pdfjsAnnots(bytes);
    expect(list.length).toBe(0);
    const task = getDocument({ data: bytes.slice(), verbosity: 0 });
    const ops = await (await (await task.promise).getPage(1)).getOperatorList();
    // paintFormXObjectBegin appears for our burned-in appearance.
    expect(ops.fnArray.length).toBeGreaterThan(5);
    await task.destroy();
  });
});
