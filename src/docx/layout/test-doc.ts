/** Test-only helpers for building documents in layout/render tests. Import only from *.test.ts. */
import type { Block, DocxDocument, ParaProps, Paragraph, RunProps, Table, TableCell } from '../model';
import { buildIndex, newId } from '../model';
import { createEmptyDocument } from '../io';
import { FixedMeasurer } from './measure';
import { LayoutEngine } from './engine';

export function para(text: string, props: ParaProps = {}, rp: RunProps = {}): Paragraph {
  return { type: 'p', id: newId('p'), props, inlines: text ? [{ type: 'text', props: rp, text }] : [], rev: 0 };
}

export function cell(text: string, w?: number): TableCell {
  return { id: newId('c'), props: w ? { w: { w, type: 'dxa' } } : {}, blocks: [para(text)] };
}

export function table(rows: string[][], opts: { header?: number; style?: string; widths?: number[] } = {}): Table {
  const cols = rows[0]?.length ?? 1;
  const widths = opts.widths ?? new Array<number>(cols).fill(Math.floor(9360 / cols));
  return {
    type: 'tbl',
    id: newId('t'),
    props: { style: opts.style ?? 'TableGrid', w: { w: 0, type: 'auto' } },
    grid: widths,
    rows: rows.map((r, i) => ({ id: newId('r'), props: i < (opts.header ?? 0) ? { header: true } : {}, cells: r.map((t, j) => cell(t, widths[j])) })),
    rev: 0,
  };
}

/** A blank document (Letter, 1" margins, Normal: Calibri 11pt, after 8pt, 1.08 lines) with the given body. */
export function docWith(blocks: Block[]): DocxDocument {
  const doc = createEmptyDocument();
  doc.body.blocks = blocks;
  buildIndex(doc);
  return doc;
}

/** Engine with a deterministic measurer: every character is 0.5em wide. */
export function engineFor(doc: DocxDocument): LayoutEngine {
  return new LayoutEngine(doc, { measurer: new FixedMeasurer(0.5) });
}

export function words(n: number, word = 'lorem'): string {
  return new Array<string>(n).fill(word).join(' ');
}
