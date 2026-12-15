/**
 * Form fields on save: set changed values and regenerate the appearance of exactly those fields
 * (one field's problem never blocks the others), keep the fields of merged files fillable, and
 * flatten widgets into the page content.
 */
import {
  PDFArray,
  PDFCheckBox,
  PDFDict,
  PDFDropdown,
  PDFHexString,
  PDFName,
  PDFNumber,
  PDFOptionList,
  PDFRadioGroup,
  PDFRef,
  PDFStream,
  PDFString,
  PDFTextField,
  type PDFDocument,
  type PDFField,
  type PDFFont,
  type PDFPage,
} from 'pdf-lib';
import type { FieldChange } from '../forms/store';
import { drawImageOps, encodable, rasterImage, type TextRasterizer } from './unicode';
import { rgbToHex } from '../annots/model';

const str = (o: unknown): string => (o instanceof PDFString || o instanceof PDFHexString ? o.decodeText() : '');

/** Terminal fields under `roots`, by fully qualified name (as pdf.js reports it in the source file). */
function terminalFields(doc: PDFDocument, roots: Iterable<PDFRef>): Map<string, PDFRef> {
  const ctx = doc.context;
  const out = new Map<string, PDFRef>();
  const walk = (ref: PDFRef, prefix: string, depth: number) => {
    const d = ctx.lookupMaybe(ref, PDFDict);
    if (!d || depth > 32) return;
    const t = str(d.lookup(PDFName.of('T')));
    const name = t ? (prefix ? prefix + '.' + t : t) : prefix;
    const kids = d.lookupMaybe(PDFName.of('Kids'), PDFArray);
    const fieldKids = kids ? kids.asArray().filter((k): k is PDFRef => k instanceof PDFRef && !!ctx.lookupMaybe(k, PDFDict)?.get(PDFName.of('T'))) : [];
    if (!fieldKids.length) out.set(name, ref);
    else for (const k of fieldKids) walk(k, name, depth + 1);
  };
  for (const r of roots) walk(r, '', 0);
  return out;
}

/**
 * Copied pages bring their widgets (and, through /Parent, their field trees) but the fields are not
 * listed in our AcroForm: register their root fields so merged forms stay fillable. A root whose
 * name is already taken is renamed ("name_2"): same-named fields would otherwise share one value.
 * Returns the source's terminal fields by their original name.
 */
export function adoptFields(doc: PDFDocument, pages: PDFPage[]): Map<string, PDFRef> {
  const ctx = doc.context;
  const roots = new Set<PDFRef>();
  for (const p of pages) {
    const arr = p.node.Annots();
    if (!arr) continue;
    for (let i = 0; i < arr.size(); i++) {
      const ref = arr.get(i);
      if (!(ref instanceof PDFRef)) continue;
      let d = ctx.lookupMaybe(ref, PDFDict);
      if (d?.get(PDFName.of('Subtype'))?.toString() !== '/Widget') continue;
      let root = ref;
      for (let depth = 0; d && depth < 32; depth++) {
        const parent = d.get(PDFName.of('Parent'));
        if (!(parent instanceof PDFRef)) break;
        root = parent;
        d = ctx.lookupMaybe(parent, PDFDict);
      }
      roots.add(root);
    }
  }
  if (!roots.size) return new Map();
  const terminals = terminalFields(doc, roots);
  let acro = doc.catalog.lookupMaybe(PDFName.of('AcroForm'), PDFDict);
  if (!acro) {
    acro = ctx.obj({ Fields: [] }) as PDFDict;
    doc.catalog.set(PDFName.of('AcroForm'), ctx.register(acro));
  }
  let fields = acro.lookupMaybe(PDFName.of('Fields'), PDFArray);
  if (!fields) {
    fields = ctx.obj([]) as PDFArray;
    acro.set(PDFName.of('Fields'), fields);
  }
  const have = new Set(fields.asArray().map((r) => r.toString()));
  const names = new Set(fields.asArray().map((r) => (r instanceof PDFRef ? str(ctx.lookupMaybe(r, PDFDict)?.lookup(PDFName.of('T'))) : '')));
  for (const r of roots) {
    if (have.has(r.toString())) continue;
    const d = ctx.lookupMaybe(r, PDFDict);
    const t = str(d?.lookup(PDFName.of('T')));
    if (d && t && names.has(t)) {
      let i = 2;
      while (names.has(`${t}_${i}`)) i++;
      d.set(PDFName.of('T'), PDFHexString.fromText(`${t}_${i}`));
      names.add(`${t}_${i}`);
    } else if (t) names.add(t);
    fields.push(r);
  }
  return terminals;
}

function setValue(field: PDFField, v: FieldChange['value']): void {
  if (field instanceof PDFTextField) field.setText(typeof v === 'string' ? v : v.join('\n'));
  else if (field instanceof PDFCheckBox) {
    if (v && v !== 'Off') field.check();
    else field.uncheck();
  } else if (field instanceof PDFRadioGroup) {
    if (typeof v === 'string' && v !== 'Off') field.select(v);
    else field.clear();
  } else if (field instanceof PDFDropdown || field instanceof PDFOptionList) {
    const list = Array.isArray(v) ? v : v ? [v] : [];
    if (list.length) field.select(list.length === 1 ? list[0] : list);
    else field.clear();
  }
}

/** Visible text of a field for its appearance. */
function displayText(field: PDFField): string {
  if (field instanceof PDFTextField) return field.getText() ?? '';
  if (field instanceof PDFDropdown || field instanceof PDFOptionList) return field.getSelected().join('\n');
  return '';
}

/** Appearance drawn by the platform for a value Helvetica cannot encode. */
function rasterAppearance(doc: PDFDocument, field: PDFField, text: string, raster: TextRasterizer): void {
  const ctx = doc.context;
  const da = field.acroField.getDefaultAppearance() ?? '';
  const daSize = Number(/([\d.]+)\s+Tf/.exec(da)?.[1] ?? 0);
  const col = /([\d.]+)\s+([\d.]+)\s+([\d.]+)\s+rg/.exec(da);
  const gray = /([\d.]+)\s+g(\s|$)/.exec(da);
  const color = col ? rgbToHex([+col[1], +col[2], +col[3]], 1) : gray ? rgbToHex([+gray[1], +gray[1], +gray[1]], 1) : '#000000';
  const multiline = (field instanceof PDFTextField && field.isMultiline()) || field instanceof PDFOptionList;
  const q = field.acroField.dict.lookup(PDFName.of('Q'));
  const align = q instanceof PDFNumber ? q.asNumber() : 0;
  for (const w of field.acroField.getWidgets()) {
    const r = w.getRectangle();
    if (r.width <= 0 || r.height <= 0) continue;
    const size = daSize > 0 ? daSize : multiline ? 12 : Math.max(4, Math.min(r.height * 0.7, 14));
    const img = raster({ text, width: r.width, height: r.height, fontSize: size, multiline, align, pad: 2, middle: !multiline });
    if (!img) throw new Error('text could not be drawn');
    const bg = w.getAppearanceCharacteristics()?.getBackgroundColor();
    let ops = '';
    if (bg && bg.length === 3) ops += `${bg.join(' ')} rg 0 0 ${r.width} ${r.height} re f\n`;
    else if (bg && bg.length === 1) ops += `${bg[0]} g 0 0 ${r.width} ${r.height} re f\n`;
    const bc = w.getAppearanceCharacteristics()?.getBorderColor();
    const bw = w.getBorderStyle()?.getWidth() ?? 1;
    if (bc && bc.length && bw > 0) {
      const op = bc.length === 3 ? `${bc.join(' ')} RG` : bc.length === 1 ? `${bc[0]} G` : `${bc.join(' ')} K`;
      ops += `${op} ${bw} w ${bw / 2} ${bw / 2} ${r.width - bw} ${r.height - bw} re S\n`;
    }
    ops += `/Tx BMC\n${drawImageOps('SnxText', 0, 0, r.width, r.height)}\nEMC`;
    const ap = ctx.flateStream(ops, {
      Type: 'XObject',
      Subtype: 'Form',
      BBox: [0, 0, r.width, r.height],
      Resources: { XObject: { SnxText: rasterImage(ctx, img, color) } },
    });
    w.setNormalAppearance(ctx.register(ap));
  }
}

export interface FieldTarget {
  /** Source id (0 = the opened file) → terminal fields by name, for merged files. */
  sources: Map<number, Map<string, PDFRef>>;
}

/** Fill changed fields and regenerate only their appearances. */
export async function fillFields(doc: PDFDocument, changes: FieldChange[], target: FieldTarget, raster: TextRasterizer | null, warnings: string[]): Promise<void> {
  if (!changes.length) return;
  const form = doc.getForm();
  const byRef = new Map<PDFRef, PDFField>();
  if (target.sources.size) for (const f of form.getFields()) byRef.set(f.ref, f);
  let font: PDFFont | null = null;
  for (const c of changes) {
    const src = c.src ?? 0;
    try {
      const ref = src ? target.sources.get(src)?.get(c.name) : undefined;
      const field = src ? (ref ? byRef.get(ref) : undefined) : form.getFieldMaybe(c.name);
      if (!field) {
        warnings.push(`Field not found: ${c.name}`);
        continue;
      }
      setValue(field, c.value);
      font ??= await doc.embedFont('Helvetica');
      const text = displayText(field);
      if (text && !encodable(font, text)) {
        if (!raster) throw new Error('its text needs characters the standard fonts lack');
        rasterAppearance(doc, field, text, raster);
        form.markFieldAsClean(field.ref);
      } else if (field.needsAppearancesUpdate()) field.defaultUpdateAppearances(font);
    } catch (e) {
      warnings.push(`Field "${c.name}" saved without a new appearance: ${e instanceof Error ? e.message : String(e)}`);
    }
  }
}

const HIDDEN = 2;

/** Burn every visible widget's appearance into its page and remove the form (robust to fields without appearances). */
export function flattenForms(doc: PDFDocument, pages: PDFPage[], burn: (page: PDFPage, ap: PDFRef, cm: string) => void): void {
  const ctx = doc.context;
  for (const page of pages) {
    const arr = page.node.Annots();
    if (!arr) continue;
    for (let i = arr.size() - 1; i >= 0; i--) {
      const ref = arr.get(i);
      const d = ref instanceof PDFRef ? ctx.lookupMaybe(ref, PDFDict) : ref instanceof PDFDict ? ref : undefined;
      if (!d || d.get(PDFName.of('Subtype'))?.toString() !== '/Widget') continue;
      arr.remove(i);
      const flags = d.lookup(PDFName.of('F'));
      if (flags instanceof PDFNumber && flags.asNumber() & HIDDEN) continue;
      const ap = d.lookupMaybe(PDFName.of('AP'), PDFDict);
      let n = ap?.get(PDFName.of('N'));
      let nObj = n instanceof PDFRef ? ctx.lookup(n) : n;
      if (nObj instanceof PDFDict && !(nObj instanceof PDFStream)) {
        const as = d.lookup(PDFName.of('AS'));
        n = as instanceof PDFName ? nObj.get(as) : undefined;
        nObj = n instanceof PDFRef ? ctx.lookup(n) : n;
      }
      if (!(n instanceof PDFRef) || !(nObj instanceof PDFStream)) continue;
      const rect = d.lookupMaybe(PDFName.of('Rect'), PDFArray)?.asRectangle();
      if (!rect || rect.width <= 0 || rect.height <= 0) continue;
      const cm = formToRect(nObj, rect);
      if (cm) burn(page, n, cm);
    }
  }
  doc.catalog.delete(PDFName.of('AcroForm'));
}

/** "a b c d e f" mapping the form's transformed BBox onto the annotation rectangle (ISO 32000 §12.5.5). */
function formToRect(form: PDFStream, rect: { x: number; y: number; width: number; height: number }): string | null {
  const nums = (k: string) => form.dict.lookupMaybe(PDFName.of(k), PDFArray)?.asArray().map((o) => (o instanceof PDFNumber ? o.asNumber() : 0));
  const bb = nums('BBox');
  if (!bb || bb.length < 4) return null;
  const m = nums('Matrix') ?? [1, 0, 0, 1, 0, 0];
  const pts = [
    [bb[0], bb[1]],
    [bb[2], bb[1]],
    [bb[0], bb[3]],
    [bb[2], bb[3]],
  ].map(([x, y]) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]);
  const xs = pts.map((p) => p[0]);
  const ys = pts.map((p) => p[1]);
  const x0 = Math.min(...xs),
    y0 = Math.min(...ys);
  const bw = Math.max(...xs) - x0;
  const bh = Math.max(...ys) - y0;
  if (bw <= 0 || bh <= 0) return null;
  const sx = rect.width / bw;
  const sy = rect.height / bh;
  const r = (v: number) => String(Math.round(v * 10000) / 10000);
  return `${r(sx)} 0 0 ${r(sy)} ${r(rect.x - x0 * sx)} ${r(rect.y - y0 * sy)}`;
}
