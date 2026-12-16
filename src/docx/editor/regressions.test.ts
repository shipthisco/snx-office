import { afterEach, describe, expect, it } from 'vitest';
import { FixedMeasurer } from '../layout';
import { paragraphText, paragraphs, type Paragraph } from '../model';
import { docWith, para, words } from '../layout/test-doc';
import { DocxEditor } from './editor';

function mount(): HTMLElement {
  const host = document.createElement('div');
  host.style.height = '800px';
  document.body.append(host);
  return host;
}

afterEach(() => {
  document.body.replaceChildren();
});

const editor = (): DocxEditor => new DocxEditor(mount(), { measurer: new FixedMeasurer(0.5), mode: 'edit' });

function key(ed: DocxEditor, k: string, mods: Partial<KeyboardEventInit> = {}): void {
  const code = k.length === 1 ? 'Key' + k.toUpperCase() : k;
  ed.input.ta.dispatchEvent(new KeyboardEvent('keydown', { key: k, code, bubbles: true, cancelable: true, ...mods }));
}

function type(ed: DocxEditor, text: string): void {
  for (const ch of text) ed.input.ta.dispatchEvent(new InputEvent('beforeinput', { inputType: 'insertText', data: ch, bubbles: true, cancelable: true }));
}

const paras = (ed: DocxEditor): Paragraph[] => [...paragraphs(ed.doc!.body.blocks)];
const MOD = { ctrlKey: true, metaKey: false };
const pageText = (ed: DocxEditor): string => ed.host.querySelector('[data-page="0"]')!.textContent ?? '';

describe('multi-paragraph selection replacement', () => {
  it('Select All + typing replaces everything, repaints, marks dirty and undoes', () => {
    const ed = editor();
    ed.setDocument(docWith([para('Hello world'), para('Second paragraph')]));
    key(ed, 'a', MOD);
    type(ed, 'X');
    expect(paras(ed).map(paragraphText)).toEqual(['X']);
    expect(pageText(ed)).toContain('X');
    expect(pageText(ed)).not.toContain('Second');
    expect(ed.isDirty()).toBe(true);
    expect(ed.undoManager.canUndo()).toBe(true);
    // Further keystrokes keep working.
    type(ed, 'YZ');
    expect(paras(ed).map(paragraphText)).toEqual(['XYZ']);
    ed.undo();
    ed.undo();
    expect(paras(ed).map(paragraphText)).toEqual(['Hello world', 'Second paragraph']);
    expect(pageText(ed)).toContain('Second paragraph');
  });

  it('Shift+ArrowDown then Backspace deletes across paragraphs', () => {
    const ed = editor();
    ed.setDocument(docWith([para('one'), para('two'), para('three')]));
    const [p1] = paras(ed);
    ed.setSelection({ para: p1.id, offset: 1 });
    key(ed, 'ArrowDown', { shiftKey: true });
    key(ed, 'Backspace');
    expect(paras(ed).map(paragraphText)).toEqual(['owo', 'three']);
    expect(pageText(ed)).toContain('owo');
    key(ed, 'Delete');
    expect(paras(ed).map(paragraphText)).toEqual(['oo', 'three']);
    ed.undo();
    ed.undo();
    expect(paras(ed).map(paragraphText)).toEqual(['one', 'two', 'three']);
    expect(ed.sel!.focus.para).toBe(p1.id);
  });

  it('Enter over a multi-paragraph selection works', () => {
    const ed = editor();
    ed.setDocument(docWith([para('alpha'), para('beta')]));
    const [p1, p2] = paras(ed);
    ed.setSelection({ para: p1.id, offset: 2 }, { para: p2.id, offset: 2 });
    key(ed, 'Enter');
    expect(paras(ed).map(paragraphText)).toEqual(['al', 'ta']);
    ed.undo();
    expect(paras(ed).map(paragraphText)).toEqual(['alpha', 'beta']);
  });
});

describe('vertical caret moves across pages', () => {
  it('ArrowDown and ArrowUp cross page boundaries', () => {
    const ed = editor();
    const blocks = Array.from({ length: 200 }, (_, i) => para(`p${i} ` + words(3)));
    ed.setDocument(docWith(blocks));
    const ps = paras(ed);
    ed.setSelection({ para: ps[0].id, offset: 0 });
    for (let i = 0; i < 120; i++) key(ed, 'ArrowDown');
    expect(ed.selPage).toBeGreaterThan(0);
    const idx = ps.findIndex((p) => p.id === ed.sel!.focus.para);
    expect(idx).toBe(120);
    for (let i = 0; i < 120; i++) key(ed, 'ArrowUp');
    expect(ed.sel!.focus.para).toBe(ps[0].id);
    expect(ed.selPage).toBe(0);
    // Shift extension also crosses pages.
    for (let i = 0; i < 80; i++) key(ed, 'ArrowDown', { shiftKey: true });
    expect(ps.findIndex((p) => p.id === ed.sel!.focus.para)).toBe(80);
    expect(ed.sel!.anchor.para).toBe(ps[0].id);
  });
});

describe('list item font size', () => {
  it('Shift+Home over a list item does not resize its number; selecting past the mark does', () => {
    const ed = editor();
    ed.setDocument(docWith([para('one')]));
    key(ed, 'End');
    (ed.toolbar.get('numbering') as HTMLButtonElement).click();
    key(ed, 'Enter');
    type(ed, 'Num two');
    key(ed, 'Home', { shiftKey: true });
    const size = ed.toolbar.get('size') as HTMLSelectElement;
    size.value = '24';
    size.dispatchEvent(new Event('change'));
    const [p1, p2] = paras(ed);
    const run = p2.inlines[0];
    expect(run.type === 'text' && run.props.sz).toBe(48);
    expect(p2.props.rPr?.sz).toBeUndefined();
    // Selecting from the first item into the second includes the first item's mark.
    ed.setSelection({ para: p1.id, offset: 0 }, { para: p2.id, offset: 2 });
    size.value = '18';
    size.dispatchEvent(new Event('change'));
    expect(p1.props.rPr?.sz).toBe(36);
    expect(p2.props.rPr?.sz).toBeUndefined();
  });
});

describe('IME over a selection', () => {
  it('removes the selected text (also across paragraphs) when composition starts, then inserts the result', () => {
    const ed = editor();
    ed.setDocument(docWith([para('Start paragraph alpha.'), para('Second')]));
    const [p1, p2] = paras(ed);
    ed.setSelection({ para: p1.id, offset: 0 }, { para: p1.id, offset: 6 });
    ed.input.ta.dispatchEvent(new CompositionEvent('compositionstart', { data: '' }));
    expect(paragraphText(p1)).toBe('paragraph alpha.');
    expect(pageText(ed)).not.toContain('Start');
    ed.input.ta.dispatchEvent(new CompositionEvent('compositionend', { data: '漢字' }));
    expect(paragraphText(p1)).toBe('漢字paragraph alpha.');
    // Across paragraphs (used to throw in apply()).
    ed.setSelection({ para: p1.id, offset: 2 }, { para: p2.id, offset: 3 });
    ed.input.ta.dispatchEvent(new CompositionEvent('compositionstart', { data: '' }));
    expect(paras(ed).map(paragraphText)).toEqual(['漢字ond']);
    ed.input.ta.dispatchEvent(new CompositionEvent('compositionend', { data: 'か' }));
    expect(paras(ed).map(paragraphText)).toEqual(['漢字かond']);
  });
});
