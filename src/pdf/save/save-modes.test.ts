// @vitest-environment node
import { describe, expect, it } from 'vitest';
import { PDFDocument, PDFName, PDFDict, PDFArray, PDFHexString, StandardFonts } from 'pdf-lib';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { buildPdf, type SaveInput } from './write';
import { normalize, type Annot } from '../annots/model';
import { fixture, testdata } from './test-util';
import { makeEncrypted } from './test-encrypt';
import { loadPdf } from './load';
import type { RasterRequest, TextRasterizer } from './unicode';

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

const base = (original: Uint8Array, extra: Partial<SaveInput> = {}): SaveInput => ({ original, sources: [], pages: null, annots: [], removed: [], fields: [], ...extra });

async function open(bytes: Uint8Array, password?: string) {
  const task = getDocument({ data: bytes.slice(), password, verbosity: 0 });
  const doc = await task.promise;
  return { doc, done: () => task.destroy() };
}

async function annotsOf(bytes: Uint8Array, password?: string, page = 1) {
  const { doc, done } = await open(bytes, password);
  const list = (await (await doc.getPage(page)).getAnnotations()) as { subtype: string; fieldName?: string; fieldValue?: unknown; contentsObj?: { str: string }; hasAppearance?: boolean }[];
  await done();
  return list;
}

const prefixLen = (a: Uint8Array, b: Uint8Array) => {
  let i = 0;
  while (i < a.length && i < b.length && a[i] === b[i]) i++;
  return i;
};

/** Fake rasterizer for node: a solid block, records requests. */
function fakeRaster(seen: RasterRequest[]): TextRasterizer {
  return (r) => {
    seen.push(r);
    const w = Math.ceil(r.width),
      h = Math.ceil(r.height);
    return { w, h, alpha: new Uint8Array(w * h).fill(200) };
  };
}

describe('saving encrypted PDFs', () => {
  it('saves an owner-password-only (restrictions) RC4 file, keeping its encryption', async () => {
    const original = testdata('owner-only.pdf');
    const out = await buildPdf(base(original, { annots: [annot({ kind: 'rect' })] }));
    expect(out.warnings).toEqual([]);
    expect(out.mode).toBe('incremental');
    expect(prefixLen(out.bytes, original)).toBe(original.length);
    const list = await annotsOf(out.bytes);
    expect(list.some((a) => a.subtype === 'Square' && a.hasAppearance)).toBe(true);
    // Still encrypted with the same handler: our loader (and pdf.js above) decrypt it again.
    const again = await loadPdf(out.bytes, '', false);
    expect(again.crypt).not.toBeNull();
  });

  it('saves a user-password RC4 file: fills a field, adds a note, opens with the same password', async () => {
    const original = testdata('encrypted.pdf');
    await expect(buildPdf(base(original))).rejects.toThrow(/password/i);
    const out = await buildPdf(base(original, { password: 'secret', fields: [{ name: 'name', type: 'text', value: 'Zoë Müller' }], annots: [annot({ kind: 'note', contents: 'Encrypted note é', rect: [10, 10, 30, 30] })] }));
    expect(out.warnings).toEqual([]);
    await expect(open(out.bytes)).rejects.toThrow();
    const list = await annotsOf(out.bytes, 'secret');
    expect(list.find((a) => a.fieldName === 'name')?.fieldValue).toBe('Zoë Müller');
    expect(list.find((a) => a.subtype === 'Text')?.contentsObj?.str).toBe('Encrypted note é');
    // The owner password works too.
    expect((await annotsOf(out.bytes, 'owner123')).length).toBe(list.length);
  });

  for (const method of ['aesv2', 'aesv3'] as const)
    it(`round-trips ${method} files with object streams and xref streams`, async () => {
      const d = await PDFDocument.create();
      const page = d.addPage([300, 300]);
      page.drawText('Secret cargo', { x: 20, y: 250, font: await d.embedFont(StandardFonts.Helvetica) });
      d.getForm().createTextField('consignee').addToPage(page, { x: 20, y: 150, width: 200, height: 24 });
      d.setTitle('Manifest ünïcode');
      const enc = await makeEncrypted(await d.save({ useObjectStreams: false }), { method, user: 'pw', owner: 'boss', objStm: true });
      // Independent check of the generator: pdf.js opens it.
      const before = await open(enc, 'pw');
      expect((await before.doc.getMetadata()).info).toMatchObject({ Title: 'Manifest ünïcode' });
      await before.done();
      // Owner password alone authenticates as well.
      const out = await buildPdf(base(enc, { password: 'boss', fields: [{ name: 'consignee', type: 'text', value: 'Hamburg Süd' }], annots: [annot({ kind: 'ink', paths: [[10, 10, 50, 50]] })] }));
      expect(out.warnings).toEqual([]);
      expect(out.mode).toBe('incremental');
      const { doc, done } = await open(out.bytes, 'pw');
      const pg = await doc.getPage(1);
      const text = (await pg.getTextContent()).items.map((i) => ('str' in i ? i.str : '')).join('');
      expect(text).toContain('Secret cargo');
      const list = (await pg.getAnnotations()) as { subtype: string; fieldValue?: string }[];
      expect(list.find((a) => a.subtype === 'Widget')?.fieldValue).toBe('Hamburg Süd');
      expect(list.some((a) => a.subtype === 'Ink')).toBe(true);
      expect((await doc.getMetadata()).info).toMatchObject({ Title: 'Manifest ünïcode' });
      await done();
    });

  it('rewrites an encrypted file in full (still encrypted) when pages are deleted', async () => {
    const d = await PDFDocument.create();
    const font = await d.embedFont(StandardFonts.Helvetica);
    for (const t of ['KEEP-ONE', 'DROP-TWO', 'KEEP-THREE']) d.addPage([200, 200]).drawText(t, { x: 10, y: 100, font });
    const enc = await makeEncrypted(await d.save(), { method: 'aesv3', user: '', owner: 'o', objStm: true });
    const out = await buildPdf(
      base(enc, {
        pages: [
          { key: 0, src: 0, index: 0, rotate: 0 },
          { key: 2, src: 0, index: 2, rotate: 90 },
        ],
      })
    );
    expect(out.mode).toBe('full');
    const { doc, done } = await open(out.bytes);
    expect(doc.numPages).toBe(2);
    const p2 = await doc.getPage(2);
    expect((await p2.getTextContent()).items.map((i) => ('str' in i ? i.str : '')).join('')).toBe('KEEP-THREE');
    expect(p2.rotate).toBe(90);
    await done();
    expect((await loadPdf(out.bytes, '', false)).crypt).not.toBeNull();
  });
});

describe('incremental save and signatures', () => {
  it('appends only changed objects and keeps every original byte', async () => {
    const original = testdata('radio-form.pdf');
    const out = await buildPdf(base(original, { fields: [{ name: 'name', type: 'text', value: 'ACME' }] }));
    expect(out.mode).toBe('incremental');
    expect(prefixLen(out.bytes, original)).toBe(original.length);
    expect(out.bytes.length - original.length).toBeLessThan(4000);
    const list = await annotsOf(out.bytes);
    expect(list.find((a) => a.fieldName === 'name')?.fieldValue).toBe('ACME');
  });

  it('never rewrites a signed file, and reports it as signed', async () => {
    const d = await PDFDocument.create();
    const page = d.addPage([300, 300]);
    const ctx = d.context;
    const sigV = ctx.register(ctx.obj({ Type: 'Sig', Filter: 'Adobe.PPKLite', SubFilter: 'adbe.pkcs7.detached', ByteRange: [0, 10, 20, 30], Contents: PDFHexString.of('00'.repeat(64)) }));
    const widget = ctx.register(ctx.obj({ Type: 'Annot', Subtype: 'Widget', FT: 'Sig', T: PDFHexString.fromText('Signature1'), V: sigV, Rect: [0, 0, 0, 0], P: page.ref, F: 132 }));
    page.node.addAnnot(widget);
    d.catalog.set(PDFName.of('AcroForm'), ctx.obj({ Fields: [widget], SigFlags: 3 }));
    const original = await d.save({ useObjectStreams: false });
    // Adding to a signed file appends an incremental update after the signed bytes.
    const out = await buildPdf(base(original, { annots: [annot({ kind: 'rect' })], removed: [] }));
    expect(out.signed).toBe(true);
    expect(out.mode).toBe('incremental');
    expect(prefixLen(out.bytes, original)).toBe(original.length);
    // A flattened copy is a new, standalone file; the user is told it is not signed.
    const flat = await buildPdf(base(original, { flatten: true }));
    expect(flat.mode).toBe('full');
    expect(flat.warnings.join(' ')).toMatch(/not digitally signed/);
  });
});

describe('non-Latin text', () => {
  it('draws free text Helvetica cannot encode with the platform rasterizer instead of "?"', async () => {
    const seen: RasterRequest[] = [];
    const text = 'Hello 上海 Привет';
    const out = await buildPdf(base(fixture('form.pdf'), { annots: [annot({ kind: 'freetext', rect: [72, 400, 272, 440], contents: text, fontSize: 14 })] }), { raster: fakeRaster(seen) });
    expect(out.warnings).toEqual([]);
    expect(seen).toHaveLength(1);
    expect(seen[0]).toMatchObject({ text, fontSize: 14, multiline: true });
    const list = await annotsOf(out.bytes);
    const ft = list.find((a) => a.subtype === 'FreeText')!;
    expect(ft.contentsObj?.str).toBe(text);
    expect(ft.hasAppearance).toBe(true);
    // The appearance paints an image (with soft mask), no text operators with '?'.
    const doc = await PDFDocument.load(out.bytes);
    const annots = doc.getPage(0).node.Annots()!;
    const dict = doc.context.lookup(annots.get(annots.size() - 1)) as PDFDict;
    const ap = (dict.lookup(PDFName.of('AP')) as PDFDict).lookup(PDFName.of('N')) as unknown as { dict: PDFDict };
    const xo = (ap.dict.lookup(PDFName.of('Resources')) as PDFDict).lookup(PDFName.of('XObject')) as PDFDict;
    const img = xo.lookup(PDFName.of('SnxText')) as unknown as { dict: PDFDict };
    expect(img.dict.get(PDFName.of('Subtype'))?.toString()).toBe('/Image');
    expect(img.dict.get(PDFName.of('SMask'))).toBeTruthy();
  });

  it('warns (never silently) when no rasterizer exists', async () => {
    const out = await buildPdf(base(fixture('form.pdf'), { annots: [annot({ kind: 'freetext', contents: '上海' })] }), { raster: null });
    expect(out.warnings.join(' ')).toMatch(/replaced/);
  });

  it('one CJK field value no longer blocks the other fields, and the form still flattens', async () => {
    const seen: RasterRequest[] = [];
    const fields = [
      { name: 'name', type: 'text' as const, value: '上海 Shanghai' },
      { name: 'shipping', type: 'radio' as const, value: 'Air' },
    ];
    const radio = testdata('radio-form.pdf');
    const opts = (await PDFDocument.load(radio)).getForm().getRadioGroup('shipping').getOptions();
    fields[1].value = opts[1];
    const out = await buildPdf(base(radio, { fields }), { raster: fakeRaster(seen) });
    expect(out.warnings).toEqual([]);
    expect(seen.map((s) => s.text)).toEqual(['上海 Shanghai']);
    const list = await annotsOf(out.bytes);
    expect(list.find((a) => a.fieldName === 'name')?.fieldValue).toBe('上海 Shanghai');
    expect(list.find((a) => a.fieldName === 'name')?.hasAppearance).toBe(true);
    const flat = await buildPdf(base(radio, { fields, flatten: true }), { raster: fakeRaster([]) });
    expect(flat.warnings).toEqual([]);
    expect((await annotsOf(flat.bytes)).filter((a) => a.subtype === 'Widget')).toHaveLength(0);
    const doc = await PDFDocument.load(flat.bytes);
    expect(doc.catalog.get(PDFName.of('AcroForm'))).toBeUndefined();
  });
});

describe('page removal', () => {
  it('prunes bookmarks, named destinations and links that point at removed pages', async () => {
    const original = testdata('outline.pdf');
    const pages = Array.from({ length: 10 }, (_, i) => ({ key: i, src: 0, index: i, rotate: 0 })).filter((e) => e.index !== 4);
    const out = await buildPdf(base(original, { pages }));
    expect(out.mode).toBe('full');
    const { doc, done } = await open(out.bytes);
    expect(doc.numPages).toBe(9);
    const outline = (await doc.getOutline()) ?? [];
    // "Chapter Five" (page 5) has a child bookmark: it stays, without its dead destination.
    expect(outline.map((o) => o.title)).toEqual(['Intro', 'Chapter Five', 'Ünïcødé Last']);
    expect(outline[1].dest).toBeNull();
    // Every remaining destination resolves (this threw "Kid reference not found" before).
    const all = [...outline, ...outline.flatMap((o) => o.items)];
    for (const o of all) {
      if (o.dest == null) continue;
      const dest = typeof o.dest === 'string' ? await doc.getDestination(o.dest) : o.dest;
      await expect(doc.getPageIndex(dest![0] as never)).resolves.toBeGreaterThanOrEqual(0);
    }
    await done();
  });

  it('drops the objects of deleted pages from the file', async () => {
    const d = await PDFDocument.create();
    const font = await d.embedFont(StandardFonts.Helvetica);
    d.addPage([200, 200]).drawText('A', { x: 10, y: 100, font });
    const big = d.addPage([200, 200]);
    for (let i = 0; i < 200; i++) big.drawText('Confidential line ' + i, { x: 10, y: i, font, size: 4 });
    const original = await d.save();
    const out = await buildPdf(base(original, { pages: [{ key: 0, src: 0, index: 0, rotate: 0 }] }));
    expect(out.bytes.length).toBeLessThan(original.length / 2);
  });
});

describe('merged files', () => {
  it('fills fields of a merged file by source, renaming clashing field names', async () => {
    const mk = async () => {
      const d = await PDFDocument.create();
      d.getForm().createTextField('name').addToPage(d.addPage([300, 300]), { x: 10, y: 10, width: 150, height: 20 });
      return d.save();
    };
    const out = await buildPdf(
      base(await mk(), {
        sources: [{ id: 4, bytes: await mk() }],
        pages: [
          { key: 0, src: 0, index: 0, rotate: 0 },
          { key: 9, src: 4, index: 0, rotate: 0 },
        ],
        fields: [
          { name: 'name', type: 'text', value: 'Original' },
          { name: 'name', src: 4, type: 'text', value: 'Merged' },
        ],
      })
    );
    expect(out.warnings).toEqual([]);
    const form = (await PDFDocument.load(out.bytes)).getForm();
    expect(form.getTextField('name').getText()).toBe('Original');
    expect(form.getTextField('name_2').getText()).toBe('Merged');
    const fields = (await PDFDocument.load(out.bytes)).catalog.lookup(PDFName.of('AcroForm'), PDFDict).lookup(PDFName.of('Fields'), PDFArray);
    expect(fields.size()).toBe(2);
  });
});
