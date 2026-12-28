import { afterEach, describe, expect, it } from 'vitest';
import { FixedMeasurer } from '../layout';
import { fixture } from '../io/test-util';
import { readDocx } from '../io';
import { cellOfParagraph, paragraphText, paragraphs, type Paragraph } from '../model';
import { docWith, para, words } from '../layout/test-doc';
import { DocxEditor } from './editor';
import { createDocxEditor } from '../index';

function mount(): HTMLElement {
  const host = document.createElement('div');
  host.style.height = '800px';
  document.body.append(host);
  return host;
}

afterEach(() => {
  document.body.replaceChildren();
});

function editor(mode: 'edit' | 'view' = 'edit'): DocxEditor {
  return new DocxEditor(mount(), { measurer: new FixedMeasurer(0.5), mode });
}

function key(ed: DocxEditor, k: string, mods: Partial<KeyboardEventInit> = {}): void {
  const code = k.length === 1 ? 'Key' + k.toUpperCase() : k;
  ed.input.ta.dispatchEvent(new KeyboardEvent('keydown', { key: k, code, bubbles: true, cancelable: true, ...mods }));
}

function type(ed: DocxEditor, text: string): void {
  for (const ch of text) ed.input.ta.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: ch, bubbles: true, cancelable: true }));
}

const paras = (ed: DocxEditor): Paragraph[] => [...paragraphs(ed.doc!.body.blocks)];
const MOD = { ctrlKey: true, metaKey: false };

describe('DocxEditor', () => {
  it('types through the input proxy, moves the caret and undoes typing word by word', () => {
    const ed = editor();
    ed.setDocument(docWith([para('Hello')]));
    const p = paras(ed)[0];
    key(ed, 'End');
    expect(ed.sel!.focus).toEqual({ para: p.id, offset: 5 });
    type(ed, ' big world');
    expect(paragraphText(p)).toBe('Hello big world');
    expect(ed.isDirty()).toBe(true);
    // The caret element follows the text.
    expect(ed.caret.el.hidden).toBe(false);
    expect(ed.host.querySelector('[data-page="0"]')!.textContent).toContain('Hello big world');
    ed.undo();
    expect(paragraphText(p)).toBe('Hello big ');
    ed.undo();
    expect(paragraphText(p)).toBe('Hello ');
    ed.undo();
    expect(paragraphText(p)).toBe('Hello');
    ed.redo();
    ed.redo();
    ed.redo();
    expect(paragraphText(p)).toBe('Hello big world');
    key(ed, 'ArrowLeft', MOD);
    expect(ed.sel!.focus.offset).toBe(10);
    key(ed, 'ArrowLeft', { shiftKey: true, ...MOD });
    expect(ed.range()!.map((x) => x.offset)).toEqual([6, 10]);
    key(ed, 'Backspace');
    expect(paragraphText(p)).toBe('Hello world');
    key(ed, 'Home');
    expect(ed.sel!.focus.offset).toBe(0);
  });

  it('applies formatting with shortcuts and the toolbar, and reflects it in the toolbar state', () => {
    const ed = editor();
    ed.setDocument(docWith([para('make me bold')]));
    const p = paras(ed)[0];
    ed.setSelection({ para: p.id, offset: 8 }, { para: p.id, offset: 12 });
    key(ed, 'b', MOD);
    const bold = p.inlines.find((i) => i.type === 'text' && i.text === 'bold');
    expect(bold && bold.type === 'text' && bold.props.b).toBe(true);
    ed.formatBar.update();
    expect(ed.toolbar.get('bold')!.classList.contains('active')).toBe(true);
    // Pending formatting at a collapsed caret.
    ed.setSelection({ para: p.id, offset: 0 });
    key(ed, 'i', MOD);
    type(ed, 'X');
    const x = p.inlines[0];
    expect(x.type === 'text' && x.text === 'X' && x.props.i).toBe(true);
    // Toolbar buttons and selects.
    ed.setSelection({ para: p.id, offset: 0 }, { para: p.id, offset: 5 });
    (ed.toolbar.get('underline') as HTMLButtonElement).click();
    const size = ed.toolbar.get('size') as HTMLSelectElement;
    size.value = '24';
    size.dispatchEvent(new Event('change'));
    const first = p.inlines[0];
    expect(first.type === 'text' && first.props.sz).toBe(48);
    expect(first.type === 'text' && first.props.u?.val).toBe('single');
    key(ed, 'e', MOD);
    expect(p.props.jc).toBe('center');
    ed.formatBar.update();
    expect(ed.toolbar.get('align-center')!.classList.contains('active')).toBe(true);
    const style = ed.toolbar.get('style') as HTMLSelectElement;
    expect([...style.options].map((o) => o.value)).toContain('Heading1');
    style.value = 'Heading1';
    style.dispatchEvent(new Event('change'));
    expect(p.props.styleId).toBe('Heading1');
  });

  it('Enter splits, Enter on an empty bullet exits the list, Shift+Enter and Ctrl+Enter insert breaks', () => {
    const ed = editor();
    ed.setDocument(docWith([para('one')]));
    key(ed, 'End');
    (ed.toolbar.get('bullets') as HTMLButtonElement).click();
    const res = ed.engine!.resolver;
    expect(res.paragraph(paras(ed)[0].props).numId).toBeTruthy();
    key(ed, 'Enter');
    type(ed, 'two');
    expect(paras(ed).map((p) => paragraphText(p))).toEqual(['one', 'two']);
    expect(res.paragraph(paras(ed)[1].props).numId).toBe(res.paragraph(paras(ed)[0].props).numId);
    key(ed, 'Enter');
    key(ed, 'Enter');
    expect(paras(ed).length).toBe(3);
    expect(res.paragraph(paras(ed)[2].props).numId).toBeUndefined();
    type(ed, 'a');
    key(ed, 'Enter', { shiftKey: true });
    key(ed, 'Enter', MOD);
    expect(paragraphText(paras(ed)[2])).toBe('a\n\f');
  });

  it('edits tables: Tab moves between cells and adds a row at the end; the context menu inserts rows', () => {
    const ed = editor();
    ed.setDocument(docWith([para('x')]));
    const host = ed.host;
    (ed.toolbar.get('table') as HTMLButtonElement).click();
    const cell = host.querySelector('[data-testid="docx-grid-cell"][data-r="2"][data-c="2"]') as HTMLElement;
    cell.click();
    const loc = cellOfParagraph(ed.doc!, ed.sel!.focus.para)!;
    expect(loc.table.rows.length).toBe(2);
    type(ed, 'A');
    key(ed, 'Tab');
    type(ed, 'B');
    expect(paragraphText(loc.table.rows[0].cells[1].blocks[0] as Paragraph)).toBe('B');
    key(ed, 'Tab');
    key(ed, 'Tab');
    key(ed, 'Tab');
    expect(loc.table.rows.length).toBe(3);
    ed.tables.openMenu(10, 10);
    const menu = host.querySelector('[data-testid="docx-context-menu"]')!;
    expect(menu).not.toBeNull();
    (menu.querySelector('[data-testid="docx-menu-row-above"]') as HTMLButtonElement).click();
    const t = ed.doc!.index.blocks.get(loc.table.id);
    expect(t && t.type === 'tbl' && t.rows.length).toBe(4);
    ed.undo();
    expect(t && t.type === 'tbl' && t.rows.length).toBe(3);
  });

  it('find & replace: next, replace one, replace all as one undo step', () => {
    const ed = editor();
    ed.setDocument(docWith([para('cat dog cat'), para('the cat')]));
    ed.findPanel.open(true);
    expect(ed.host.querySelector('[data-testid="docx-find"]')!.hasAttribute('hidden')).toBe(false);
    ed.findPanel.set('cat', 'lion');
    expect(ed.findPanel.search()).toBe(3);
    ed.findPanel.replaceOne();
    expect(paragraphText(paras(ed)[0])).toBe('lion dog cat');
    expect(ed.find_.matches.length).toBe(2);
    expect(ed.findPanel.replaceAll()).toBe(2);
    expect(paras(ed).map((p) => paragraphText(p))).toEqual(['lion dog lion', 'the lion']);
    ed.undo();
    expect(paras(ed).map((p) => paragraphText(p))).toEqual(['lion dog cat', 'the cat']);
  });

  it('copies via the clipboard event and pastes HTML from other apps', () => {
    const ed = editor();
    ed.setDocument(docWith([para('copy this text')]));
    const p = paras(ed)[0];
    ed.setSelection({ para: p.id, offset: 5 }, { para: p.id, offset: 9 });
    const store = new Map<string, string>();
    const ev = new Event('copy', { cancelable: true });
    Object.defineProperty(ev, 'clipboardData', { value: { setData: (k: string, v: string) => store.set(k, v) } });
    ed.input.ta.dispatchEvent(ev);
    expect(store.get('text/plain')).toBe('this');
    expect(store.get('text/html')).toContain('this');
    ed.setSelection({ para: p.id, offset: 14 });
    ed.input.pasteData({ html: '<p>Pasted <b>bold</b></p><h1>Head</h1><ul><li>item</li></ul>' });
    const ps = paras(ed);
    expect(paragraphText(ps[0])).toBe('copy this textPasted bold');
    expect(ps.map((x) => paragraphText(x))).toContain('Head');
    const b = ps[0].inlines.find((i) => i.type === 'text' && i.text === 'bold');
    expect(b && b.type === 'text' && b.props.b).toBe(true);
    ed.undo();
    expect(paras(ed).map((x) => paragraphText(x))).toEqual(['copy this text']);
    ed.input.pasteData({ json: store.get('application/x-snx-docx'), text: 'this' });
    expect(paragraphText(paras(ed)[0])).toBe('copy this textthis');
    // Into an empty paragraph, a multi-paragraph paste keeps the first paragraph's style; Ctrl+Shift+V is plain.
    key(ed, 'End');
    key(ed, 'Enter');
    ed.input.pasteData({ html: '<h2>Title two</h2><p>body</p>' });
    const h2 = paras(ed).find((x) => paragraphText(x) === 'Title two')!;
    expect(h2.props.styleId).toBe('Heading2');
    key(ed, 'v', { ...MOD, shiftKey: true });
    const pe = new Event('paste', { cancelable: true });
    Object.defineProperty(pe, 'clipboardData', { value: { files: [], getData: (k: string) => (k === 'text/html' ? '<b>B</b>' : k === 'text/plain' ? 'plain' : '') } });
    ed.input.ta.dispatchEvent(pe);
    const last = paras(ed).find((x) => paragraphText(x).endsWith('plain'))!;
    expect(last.inlines.every((i) => i.type !== 'text' || !i.props.b)).toBe(true);
  });

  it('is unsaved only while the text differs from the file as opened or last saved', async () => {
    const ed = editor();
    ed.setDocument(docWith([para('Hello')]));
    const p = paras(ed)[0];
    const told: boolean[] = [];
    ed.on('change', (e) => told.push(e.dirty));
    const now = (): unknown[] => [paragraphText(p), ed.isDirty(), told.at(-1)];
    key(ed, 'End');
    type(ed, 'big');
    expect(now()).toEqual(['Hellobig', true, true]);
    ed.undo();
    expect(now()).toEqual(['Hello', false, false]);
    ed.redo();
    await ed.save();
    expect(now()).toEqual(['Hellobig', false, false]);
    // Typed right after the save, it is a step of its own.
    type(ed, 'ger');
    expect(now()).toEqual(['Hellobigger', true, true]);
    ed.undo();
    expect(now()).toEqual(['Hellobig', false, false]);
    ed.undo();
    expect(now()).toEqual(['Hello', true, true]);
    ed.redo();
    expect(now()).toEqual(['Hellobig', false, false]);
    // No undo leads back to the saved text any more.
    ed.undo();
    type(ed, 'new');
    ed.undo();
    expect(now()).toEqual(['Hello', true, true]);
  });

  it('view mode refuses edits but allows selection; vertical moves keep the goal column', () => {
    const ed = editor('view');
    ed.setDocument(docWith([para(words(60)), para('short'), para(words(30))]));
    const p = paras(ed)[0];
    type(ed, 'X');
    key(ed, 'Backspace');
    expect(paragraphText(p).startsWith('lorem')).toBe(true);
    expect(ed.isDirty()).toBe(false);
    key(ed, 'ArrowRight', { shiftKey: true });
    expect(ed.range()![1].offset).toBe(1);
    ed.setMode('edit');
    ed.setSelection({ para: p.id, offset: 3 });
    key(ed, 'ArrowDown');
    const line2 = ed.caretLine()!;
    expect(line2.pl.line.start).toBeGreaterThan(0);
    expect(ed.sel!.focus.offset).toBe(line2.pl.line.start + 3);
    key(ed, 'ArrowDown');
    key(ed, 'ArrowDown');
    key(ed, 'ArrowUp');
    key(ed, 'ArrowUp');
    expect(ed.sel!.focus.offset).toBe(line2.pl.line.start + 3);
    key(ed, 'End', MOD);
    expect(ed.sel!.focus.para).toBe(paras(ed)[2].id);
    key(ed, 'a', MOD);
    expect(ed.range()![0]).toEqual({ para: p.id, offset: 0 });
    expect(ed.host.querySelectorAll('.snx-docx-sel').length).toBeGreaterThan(0);
  });

  it('edits invoice.docx, saves and reopens with text and formatting kept', async () => {
    const host = mount();
    const ed = createDocxEditor(host, { fileName: 'invoice.docx' }) as DocxEditor;
    await ed.load(fixture('invoice.docx'));
    const p = paras(ed)[1];
    ed.setSelection({ para: p.id, offset: 0 });
    type(ed, 'Edited ');
    ed.setSelection({ para: p.id, offset: 0 }, { para: p.id, offset: 6 });
    key(ed, 'b', MOD);
    expect(ed.lastEditMs).toBeLessThan(50);
    const again = readDocx(await ed.save());
    const q = [...paragraphs(again.body.blocks)][1];
    expect(paragraphText(q).startsWith('Edited ')).toBe(true);
    const r = q.inlines[0];
    expect(r.type === 'text' && r.text === 'Edited' && r.props.b).toBe(true);
    ed.destroy();
  });
});
