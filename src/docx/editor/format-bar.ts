/**
 * The formatting toolbar (built with the core Toolbar) and its state: it reflects the formatting at the selection
 * start after every selection change (once per animation frame). Also the insert-link dialog.
 */
import { h } from '../../core/dom';
import type { ToolItem } from '../../core/toolbar';
import { getParagraph, isBulletList, paragraphText, type Style } from '../model';
import * as A from './actions';
import type { DocxEditor } from './editor';
import { isCollapsed, selRange } from './commands';

const svg = (d: string): string =>
  `<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linecap="round">${d}</svg>`;
const I = {
  undo: svg('<path d="M5 3L2 6l3 3M2.5 6H10a4 4 0 010 8H7"/>'),
  redo: svg('<path d="M11 3l3 3-3 3M13.5 6H6a4 4 0 000 8h3"/>'),
  painter: svg('<path d="M3 2h9v4H3zM12 4h1.5v4H8v2.5M7 10.5h2V15H7z"/>'),
  clear: svg('<path d="M4 3h9M8.5 3L6 13M3 9l6 6M9 9l-6 6"/>'),
  left: svg('<path d="M2 3h12M2 6.5h8M2 10h12M2 13.5h8"/>'),
  center: svg('<path d="M2 3h12M4 6.5h8M2 10h12M4 13.5h8"/>'),
  right: svg('<path d="M2 3h12M6 6.5h8M2 10h12M6 13.5h8"/>'),
  justify: svg('<path d="M2 3h12M2 6.5h12M2 10h12M2 13.5h12"/>'),
  bullets: svg('<circle cx="3" cy="4" r=".8" fill="currentColor"/><circle cx="3" cy="8" r=".8" fill="currentColor"/><circle cx="3" cy="12" r=".8" fill="currentColor"/><path d="M6 4h8M6 8h8M6 12h8"/>'),
  numbers: svg('<path d="M2 2.5h1v3M2 5.5h2M6 4h8M6 8h8M6 12h8M2 9.5c0-1 2-1 2 0L2 12h2"/>'),
  outdent: svg('<path d="M2 3h12M7 6.5h7M7 10h7M2 13.5h12M5 6.5L2.5 8.25 5 10"/>'),
  indent: svg('<path d="M2 3h12M7 6.5h7M7 10h7M2 13.5h12M2.5 6.5L5 8.25 2.5 10"/>'),
  lvlDown: svg('<path d="M6 4h8M8 8h6M10 12h4M2 3l2 2-2 2"/>'),
  lvlUp: svg('<path d="M6 4h8M8 8h6M10 12h4M4 3L2 5l2 2"/>'),
  table: svg('<rect x="2" y="3" width="12" height="10" rx="1"/><path d="M2 6.5h12M2 10h12M6 3v10M10 3v10"/>'),
  image: svg('<rect x="2" y="3" width="12" height="10" rx="1"/><circle cx="6" cy="6.5" r="1"/><path d="M2.5 12l4-4 3 3 2-2 2.5 2.5"/>'),
  link: svg('<path d="M7 9a3 3 0 004 0l2-2a3 3 0 00-4-4l-1 1M9 7a3 3 0 00-4 0l-2 2a3 3 0 004 4l1-1"/>'),
  pagebreak: svg('<path d="M3 2v4h10V2M3 14v-4h10v4M1.5 8h2M5.5 8h2M9.5 8h2M13.5 8h1"/>'),
};

const FONTS = ['Calibri', 'Cambria', 'Aptos', 'Arial', 'Times New Roman', 'Courier New', 'Georgia', 'Verdana', 'Tahoma', 'Trebuchet MS', 'Garamond', 'Segoe UI', 'Helvetica'];
const SPACINGS = ['1', '1.15', '1.5', '2', '2.5', '3'];
const PARA_SPACE = ['0', '3', '6', '8', '10', '12', '18', '24'];
const HIGHLIGHTS = ['none', 'yellow', 'green', 'cyan', 'magenta', 'blue', 'red', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray', 'black'];
const COMMON_STYLES = ['Normal', 'Title', 'Subtitle', 'Heading1', 'Heading2', 'Heading3', 'Heading4', 'Heading5', 'Heading6', 'Quote', 'IntenseQuote', 'ListParagraph', 'NoSpacing'];

function styleLabel(s: Style): string {
  const n = s.name ?? s.id;
  return n.charAt(0).toUpperCase() + n.slice(1);
}

export class FormatBar {
  private groups: HTMLElement[] = [];
  private imageInput: HTMLInputElement;
  private dialog: HTMLElement | null = null;

  constructor(private ed: DocxEditor) {
    const tb = ed.toolbar;
    const add = (items: ToolItem[]): void => {
      tb.group(items);
      this.groups.push(tb.el.lastElementChild as HTMLElement);
    };
    add([
      { id: 'undo', label: 'Undo', icon: I.undo, run: () => ed.undo() },
      { id: 'redo', label: 'Redo', icon: I.redo, run: () => ed.redo() },
      { id: 'painter', label: 'Format painter', icon: I.painter, toggle: true, run: () => A.togglePainter(ed) },
      { id: 'clear', label: 'Clear formatting', icon: I.clear, run: () => A.clearFormatting(ed) },
    ]);
    add([
      { id: 'style', label: 'Paragraph style', width: 120, options: [{ value: 'Normal', label: 'Normal' }], run: (v) => A.setStyle(ed, v) },
      { id: 'font', label: 'Font', width: 130, options: FONTS.map((f) => ({ value: f, label: f })), run: (v) => A.setFont(ed, v) },
      { id: 'size', label: 'Font size', width: 58, options: A.SIZES.map((s) => ({ value: String(s), label: String(s) })), run: (v) => A.setFontSize(ed, Number(v)) },
      { id: 'grow', label: 'Increase font size', icon: 'A<sup>+</sup>', run: () => A.growFont(ed, 1) },
      { id: 'shrink', label: 'Decrease font size', icon: 'A<sup>−</sup>', run: () => A.growFont(ed, -1) },
    ]);
    add([
      { id: 'bold', label: 'Bold', icon: '<b>B</b>', toggle: true, run: () => A.toggle(ed, 'b') },
      { id: 'italic', label: 'Italic', icon: '<i style="font-family:serif">I</i>', toggle: true, run: () => A.toggle(ed, 'i') },
      { id: 'underline', label: 'Underline', icon: '<u>U</u>', toggle: true, run: () => A.toggle(ed, 'u') },
      { id: 'strike', label: 'Strikethrough', icon: '<s>S</s>', toggle: true, run: () => A.toggle(ed, 'strike') },
      { id: 'sub', label: 'Subscript', icon: 'x<sub>2</sub>', toggle: true, run: () => A.toggle(ed, 'subscript') },
      { id: 'sup', label: 'Superscript', icon: 'x<sup>2</sup>', toggle: true, run: () => A.toggle(ed, 'superscript') },
      { id: 'color', color: true, label: 'Text color', run: (v) => A.setColor(ed, v) },
      { id: 'highlight', label: 'Highlight', width: 92, options: HIGHLIGHTS.map((c) => ({ value: c, label: c === 'none' ? 'No highlight' : c })), run: (v) => A.setHighlight(ed, v) },
    ]);
    add([
      { id: 'align-left', label: 'Align left', icon: I.left, toggle: true, run: () => A.align(ed, 'left') },
      { id: 'align-center', label: 'Center', icon: I.center, toggle: true, run: () => A.align(ed, 'center') },
      { id: 'align-right', label: 'Align right', icon: I.right, toggle: true, run: () => A.align(ed, 'right') },
      { id: 'align-justify', label: 'Justify', icon: I.justify, toggle: true, run: () => A.align(ed, 'both') },
      { id: 'line-spacing', label: 'Line spacing', width: 58, options: SPACINGS.map((s) => ({ value: s, label: s })), run: (v) => A.lineSpacing(ed, Number(v)) },
      { id: 'space-before', label: 'Spacing before (pt)', width: 58, options: PARA_SPACE.map((s) => ({ value: s, label: '↑' + s })), run: (v) => A.paraSpacing(ed, 'before', Number(v)) },
      { id: 'space-after', label: 'Spacing after (pt)', width: 58, options: PARA_SPACE.map((s) => ({ value: s, label: '↓' + s })), run: (v) => A.paraSpacing(ed, 'after', Number(v)) },
      { id: 'outdent', label: 'Decrease indent', icon: I.outdent, run: () => A.indent(ed, -1) },
      { id: 'indent', label: 'Increase indent', icon: I.indent, run: () => A.indent(ed, 1) },
    ]);
    add([
      { id: 'bullets', label: 'Bullets', icon: I.bullets, toggle: true, run: () => A.toggleList(ed, 'bullet') },
      { id: 'numbering', label: 'Numbering', icon: I.numbers, toggle: true, run: () => A.toggleList(ed, 'decimal') },
      { id: 'level-up', label: 'Decrease list level', icon: I.lvlUp, run: () => A.listLevel(ed, -1) },
      { id: 'level-down', label: 'Increase list level', icon: I.lvlDown, run: () => A.listLevel(ed, 1) },
    ]);
    add([
      { id: 'table', label: 'Insert table', icon: I.table, run: () => ed.tables.openPicker(tb.get('table')!) },
      { id: 'image', label: 'Insert image', icon: I.image, run: () => this.imageInput.click() },
      { id: 'link', label: 'Insert link', icon: I.link, run: () => this.openLinkDialog() },
      { id: 'pagebreak', label: 'Page break', icon: I.pagebreak, run: () => A.insertBreak(ed, 'page') },
    ]);
    for (const g of this.groups) g.classList.add('snx-edit-only');
    for (const id of this.ids()) tb.get(id)?.setAttribute('data-testid', 'docx-tb-' + id);
    // Formatting first, then the viewer's zoom / print groups, then the find bar.
    tb.el.prepend(...this.groups);
    this.imageInput = h('input', { type: 'file', accept: 'image/*', style: 'display:none', 'data-testid': 'docx-image-input' });
    this.imageInput.addEventListener('change', () => {
      const f = this.imageInput.files?.[0];
      if (f) void A.insertImageFile(ed, f, f.name);
      this.imageInput.value = '';
    });
    ed.app.append(this.imageInput);
  }

  private *ids(): Generator<string> {
    yield* ['undo', 'redo', 'painter', 'clear', 'style', 'font', 'size', 'grow', 'shrink', 'bold', 'italic', 'underline', 'strike', 'sub', 'sup', 'color', 'highlight'];
    yield* ['align-left', 'align-center', 'align-right', 'align-justify', 'line-spacing', 'space-before', 'space-after', 'outdent', 'indent'];
    yield* ['bullets', 'numbering', 'level-up', 'level-down', 'table', 'image', 'link', 'pagebreak'];
  }

  /** A document was loaded: style list. */
  onDocument(): void {
    const ed = this.ed;
    const doc = ed.doc;
    const sel = ed.toolbar.get('style') as HTMLSelectElement | undefined;
    if (!doc || !sel) return;
    const paraStyles = [...doc.styles.styles.values()].filter((s) => s.type === 'paragraph');
    const common = new Set(COMMON_STYLES);
    const shown = paraStyles.filter((s) => common.has(s.id) || (s.qFormat && !s.semiHidden));
    shown.sort((a, b) => (a.uiPriority ?? 99) - (b.uiPriority ?? 99) || styleLabel(a).localeCompare(styleLabel(b)));
    sel.replaceChildren(...shown.map((s) => h('option', { value: s.id }, ed.tr(styleLabel(s)))));
    this.update();
  }

  private setSelect(id: string, value: string, label = value): void {
    const s = this.ed.toolbar.get(id) as HTMLSelectElement | undefined;
    if (!s) return;
    if (value && ![...s.options].some((o) => o.value === value)) s.append(h('option', { value }, label));
    if (s.value !== value) s.value = value;
  }

  /** Reflect the selection's formatting. */
  update(): void {
    const ed = this.ed;
    const tb = ed.toolbar;
    tb.setDisabled('undo', !ed.undoManager.canUndo());
    tb.setDisabled('redo', !ed.undoManager.canRedo());
    tb.setActive('painter', !!ed.painter);
    const e = A.effective(ed);
    if (!e || !ed.doc) return;
    const { run, para } = e;
    tb.setActive('bold', run.bold);
    tb.setActive('italic', run.italic);
    tb.setActive('underline', A.isOn(run, 'u'));
    tb.setActive('strike', run.strike);
    tb.setActive('sub', run.vertAlign === 'subscript');
    tb.setActive('sup', run.vertAlign === 'superscript');
    this.setSelect('font', run.font);
    this.setSelect('size', String(run.sz / 2));
    const st = ed.doc.styles.styles.get(para.styleId);
    this.setSelect('style', para.styleId, st ? styleLabel(st) : para.styleId);
    tb.setValue('color', '#' + (run.color && /^[0-9a-f]{6}$/i.test(run.color) ? run.color : '000000').toLowerCase());
    this.setSelect('highlight', (run.props.highlight as string | undefined) ?? 'none');
    const jc = para.jc === 'both' || para.jc === 'distribute' ? 'justify' : para.jc === 'center' || para.jc === 'right' ? para.jc : 'left';
    for (const a of ['left', 'center', 'right', 'justify']) tb.setActive('align-' + a, a === jc);
    this.setSelect('line-spacing', para.lineRule === 'auto' ? String(Math.round((para.line / 240) * 100) / 100) : '');
    this.setSelect('space-before', String(Math.round(para.spacingBefore / 20)), '↑' + Math.round(para.spacingBefore / 20));
    this.setSelect('space-after', String(Math.round(para.spacingAfter / 20)), '↓' + Math.round(para.spacingAfter / 20));
    const bullet = !!para.numId && isBulletList(ed.doc.numbering, para.numId, para.ilvl);
    tb.setActive('bullets', bullet);
    tb.setActive('numbering', !!para.numId && !bullet);
  }

  // ------------------------------------------------------------------ link dialog

  openLinkDialog(): void {
    const ed = this.ed;
    if (!ed.isEditable() || !ed.sel || !ed.doc) return;
    if (ed.doc.trackAs) return ed.refuse();
    this.dialog?.remove();
    const t = (s: string): string => ed.tr(s);
    const [a, b] = selRange(ed.doc, ed.sel);
    const selected = a.para === b.para && !isCollapsed(ed.sel) ? paragraphText(getParagraph(ed.doc, a.para)).slice(a.offset, b.offset) : '';
    const url = h('input', { type: 'url', placeholder: 'https://', 'data-testid': 'docx-link-url', 'aria-label': t('Address') });
    const text = h('input', { type: 'text', value: selected, 'data-testid': 'docx-link-text', 'aria-label': t('Text to display') });
    const ok = h('button', { type: 'button', class: 'snx-tb-btn snx-docx-primary', 'data-testid': 'docx-link-ok' }, t('Insert'));
    const cancel = h('button', { type: 'button', class: 'snx-tb-btn', 'data-testid': 'docx-link-cancel' }, t('Cancel'));
    const dlg = h(
      'div',
      { class: 'snx-dialog snx-docx-linkdlg', 'data-testid': 'docx-link-dialog', role: 'dialog', 'aria-label': t('Insert link') },
      h('label', {}, t('Text to display'), text),
      h('label', {}, t('Address'), url),
      h('div', { class: 'snx-docx-dlg-buttons' }, cancel, ok)
    );
    const close = (): void => {
      dlg.remove();
      if (this.dialog === dlg) this.dialog = null;
      ed.focus();
    };
    const sel = ed.sel;
    ok.addEventListener('click', () => {
      const u = url.value.trim();
      if (!u) return url.focus();
      const href = /^[a-z][\w+.-]*:|^#/i.test(u) ? u : 'https://' + u;
      ed.setSelection(sel.anchor, sel.focus);
      A.insertLink(ed, href, text.value);
      close();
    });
    cancel.addEventListener('click', close);
    dlg.addEventListener('keydown', (e) => {
      e.stopPropagation();
      if (e.key === 'Enter') ok.click();
      else if (e.key === 'Escape') close();
    });
    ed.app.append(dlg);
    this.dialog = dlg;
    url.focus();
  }
}
