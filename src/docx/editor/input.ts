/**
 * Keyboard, text input, IME composition and clipboard, through one hidden textarea that follows the caret (so IME
 * candidate windows open in place). The textarea never keeps text: committed input is applied to the model and
 * the textarea is cleared. During composition the textarea is made visible at the caret to show the provisional
 * text, and the result is inserted on compositionend.
 */
import { getParagraph, inlinesLength, insertBlocksAt, plainText, setParagraphProps } from '../model';
import * as A from './actions';
import { isCollapsed, typeText as typeCmd, combine } from './commands';
import { fragment, INTERNAL_MIME, parseClipboard, serialize } from './clipboard';
import type { DocxEditor, Motion } from './editor';

const IS_MAC = typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.platform || navigator.userAgent);

/** The last copy, for pasting when the browser drops the custom clipboard type. */
let lastCopy: { html: string; json: string } | null = null;

export class InputController {
  readonly ta: HTMLTextAreaElement;
  private composing = false;
  private skipInput = false;
  private plainPaste = false;

  constructor(private ed: DocxEditor) {
    const d = ed.host.ownerDocument;
    const ta = d.createElement('textarea');
    ta.className = 'snx-docx-input';
    ta.dataset['testid'] = 'docx-input';
    ta.setAttribute('autocomplete', 'off');
    ta.setAttribute('autocorrect', 'off');
    ta.setAttribute('autocapitalize', 'off');
    ta.setAttribute('spellcheck', 'false');
    ta.setAttribute('wrap', 'off');
    ta.setAttribute('aria-label', ed.tr('Document text'));
    ta.setAttribute('aria-multiline', 'true');
    this.ta = ta;
    ta.addEventListener('keydown', this.onKeyDown);
    ta.addEventListener('beforeinput', this.onBeforeInput as EventListener);
    ta.addEventListener('input', this.onInput);
    ta.addEventListener('compositionstart', this.onCompStart);
    ta.addEventListener('compositionend', this.onCompEnd as EventListener);
    ta.addEventListener('copy', (e) => this.onCopy(e, false));
    ta.addEventListener('cut', (e) => this.onCopy(e, true));
    ta.addEventListener('paste', this.onPaste);
  }

  /** Follow the caret (layer coordinates). */
  moveTo(x: number, y: number, h: number): void {
    const s = this.ta.style;
    s.transform = `translate(${x}px,${y}px)`;
    s.height = h + 'px';
    s.fontSize = Math.max(8, Math.round(h * 0.8)) + 'px';
  }

  // ------------------------------------------------------------------ keys

  private onKeyDown = (e: KeyboardEvent): void => {
    if (e.isComposing || this.composing || e.keyCode === 229) return;
    const ed = this.ed;
    const mod = IS_MAC ? e.metaKey : e.ctrlKey;
    const wordMod = IS_MAC ? e.altKey : e.ctrlKey;
    const shift = e.shiftKey;
    let motion: Motion | null = null;
    let handled = true;
    switch (e.key) {
      case 'ArrowLeft':
        motion = IS_MAC && e.metaKey ? 'lineStart' : wordMod ? 'wordLeft' : 'left';
        break;
      case 'ArrowRight':
        motion = IS_MAC && e.metaKey ? 'lineEnd' : wordMod ? 'wordRight' : 'right';
        break;
      case 'ArrowUp':
        motion = IS_MAC && e.metaKey ? 'docStart' : 'up';
        break;
      case 'ArrowDown':
        motion = IS_MAC && e.metaKey ? 'docEnd' : 'down';
        break;
      case 'Home':
        motion = e.ctrlKey || e.metaKey ? 'docStart' : 'lineStart';
        break;
      case 'End':
        motion = e.ctrlKey || e.metaKey ? 'docEnd' : 'lineEnd';
        break;
      case 'PageUp':
        motion = 'pageUp';
        break;
      case 'PageDown':
        motion = 'pageDown';
        break;
      case 'Backspace':
        A.backspace(ed, wordMod);
        break;
      case 'Delete':
        A.del(ed, wordMod);
        break;
      case 'Enter':
        if (shift) A.insertBreak(ed, 'line');
        else if (e.ctrlKey || e.metaKey) A.insertBreak(ed, 'page');
        else A.enter(ed);
        break;
      case 'Tab':
        if (mod || e.altKey) handled = false;
        else A.tab(ed, shift);
        break;
      case 'Escape':
        if (ed.painter) A.togglePainter(ed);
        else if (ed.findPanel.isOpen()) ed.findPanel.close();
        else if (!ed.tools.exitHeaderFooter()) ed.tables.closeMenu();
        break;
      default:
        handled = false;
    }
    if (motion) {
      A.breakMerge(ed);
      ed.move(motion, shift);
    }
    if (!handled && mod && !e.altKey) handled = this.shortcut(e);
    if (handled) {
      e.preventDefault();
      e.stopPropagation();
    }
  };

  /** Ctrl/Cmd shortcuts. Returns true when handled. Copy/cut/paste are left to the native clipboard events. */
  private shortcut(e: KeyboardEvent): boolean {
    const ed = this.ed;
    const k = e.code.startsWith('Key') ? e.code.slice(3).toLowerCase() : e.key.toLowerCase();
    const shift = e.shiftKey;
    switch (k) {
      case 'b':
        A.toggle(ed, 'b');
        return true;
      case 'i':
        A.toggle(ed, 'i');
        return true;
      case 'u':
        A.toggle(ed, 'u');
        return true;
      case 'e':
        A.align(ed, 'center');
        return true;
      case 'l':
        if (shift) A.toggleList(ed, 'bullet');
        else A.align(ed, 'left');
        return true;
      case 'r':
        A.align(ed, 'right');
        return true;
      case 'j':
        A.align(ed, 'both');
        return true;
      case 'z':
        if (shift) ed.redo();
        else ed.undo();
        return true;
      case 'y':
        ed.redo();
        return true;
      case 'k':
        ed.formatBar.openLinkDialog();
        return true;
      case 'a':
        ed.selectAll();
        return true;
      case 'f':
        ed.findPanel.open(false);
        return true;
      case 'h':
        ed.findPanel.open(true);
        return true;
      case 's':
        void ed.save();
        return true;
      case ']':
      case 'bracketright':
        A.growFont(ed, 1);
        return true;
      case '[':
      case 'bracketleft':
        A.growFont(ed, -1);
        return true;
      case 'v':
        this.plainPaste = shift;
        return false;
      case 'c':
      case 'x':
        this.primeCopy();
        return false;
      default:
        return false;
    }
  }

  /** Give the textarea a selection so the browser dispatches copy/cut to it (our handler supplies the data). */
  primeCopy(): void {
    const ed = this.ed;
    if (!ed.sel || isCollapsed(ed.sel)) return;
    this.ta.value = ' ';
    this.ta.select();
    this.skipInput = true;
    setTimeout(() => {
      this.ta.value = '';
      this.skipInput = false;
    }, 0);
  }

  // ------------------------------------------------------------------ text input

  private onBeforeInput = (e: InputEvent): void => {
    if (this.composing || e.isComposing) return;
    const ed = this.ed;
    const t = e.inputType;
    if (t === 'insertCompositionText') return;
    e.preventDefault();
    switch (t) {
      case 'insertText':
      case 'insertReplacementText':
        A.typeText(ed, e.data ?? e.dataTransfer?.getData('text/plain') ?? '');
        break;
      case 'insertLineBreak':
        A.insertBreak(ed, 'line');
        break;
      case 'insertParagraph':
        A.enter(ed);
        break;
      case 'deleteContentBackward':
        A.backspace(ed, false);
        break;
      case 'deleteWordBackward':
        A.backspace(ed, true);
        break;
      case 'deleteContentForward':
        A.del(ed, false);
        break;
      case 'deleteWordForward':
        A.del(ed, true);
        break;
      case 'historyUndo':
        ed.undo();
        break;
      case 'historyRedo':
        ed.redo();
        break;
      case 'formatBold':
        A.toggle(ed, 'b');
        break;
      case 'formatItalic':
        A.toggle(ed, 'i');
        break;
      case 'formatUnderline':
        A.toggle(ed, 'u');
        break;
      default:
        // Paste / drop arrive as clipboard events; anything else is ignored.
        break;
    }
  };

  /** Fallback for engines that skip beforeinput: commit whatever reached the textarea. */
  private onInput = (): void => {
    if (this.composing) return;
    const v = this.ta.value;
    if (!v) return;
    this.ta.value = '';
    if (this.skipInput) return;
    A.typeText(this.ed, v.replace(/\r?\n/g, ''));
  };

  private onCompStart = (): void => {
    const ed = this.ed;
    this.composing = true;
    if (ed.isEditable() && ed.sel && !isCollapsed(ed.sel)) ed.apply(typeCmd(ed.doc!, ed.sel, ''));
    this.ta.classList.add('composing');
    ed.caret.hide();
  };

  private onCompEnd = (e: CompositionEvent): void => {
    this.composing = false;
    this.ta.classList.remove('composing');
    const text = e.data || this.ta.value;
    this.ta.value = '';
    this.skipInput = true;
    setTimeout(() => (this.skipInput = false), 0);
    if (text) A.typeText(this.ed, text);
    else this.ed.paintCaret(false);
  };

  // ------------------------------------------------------------------ clipboard

  private onCopy(e: ClipboardEvent, cut: boolean): void {
    const ed = this.ed;
    e.preventDefault();
    this.ta.value = '';
    if (!ed.doc || !ed.sel || isCollapsed(ed.sel) || !e.clipboardData) return;
    const data = serialize(ed.doc, fragment(ed.doc, ed.sel));
    e.clipboardData.setData('text/plain', data.text);
    e.clipboardData.setData('text/html', data.html);
    try {
      e.clipboardData.setData(INTERNAL_MIME, data.json);
    } catch {
      /* custom types unsupported */
    }
    lastCopy = { html: data.html, json: data.json };
    if (cut && ed.isEditable()) ed.apply(typeCmd(ed.doc, ed.sel, ''), { label: 'Cut' });
  }

  private onPaste = (e: ClipboardEvent): void => {
    e.preventDefault();
    const plain = this.plainPaste;
    this.plainPaste = false;
    const ed = this.ed;
    const cd = e.clipboardData;
    if (!cd || !ed.isEditable()) return;
    const files = Array.from(cd.files ?? []).filter((f) => f.type.startsWith('image/'));
    const html = cd.getData('text/html');
    if (files.length && !html) {
      void A.insertImageFile(ed, files[0], files[0].name);
      return;
    }
    let json = cd.getData(INTERNAL_MIME);
    if (!json && lastCopy && html && html === lastCopy.html) json = lastCopy.json;
    this.pasteData({ json, html, text: cd.getData('text/plain') }, plain);
  };

  /** Paste clipboard data at the selection (used by the paste event and the context menu). */
  pasteData(data: { json?: string; html?: string; text?: string }, plain = false): void {
    const ed = this.ed;
    if (!ed.isEditable() || !ed.sel || !ed.doc) return;
    A.breakMerge(ed);
    const cleared = isCollapsed(ed.sel) ? null : typeCmd(ed.doc, ed.sel, '');
    const at = cleared?.caret ?? ed.sel.focus;
    const blocks = parseClipboard(ed.doc, at, data, plain);
    if (!blocks.length) return void (cleared && ed.apply(cleared));
    const first = blocks[0];
    // ponytail: a tracked paste of one paragraph of plain text is typed in; anything else pastes untracked.
    const text = first.type === 'p' ? plainText(first.inlines) : '';
    if (ed.doc.trackAs && blocks.length === 1 && first.type === 'p' && text.length === inlinesLength(first.inlines)) {
      return void ed.apply(combine(cleared, typeCmd(ed.doc, { anchor: at, focus: at }, text)), { label: 'Paste' });
    }
    // Pasting paragraphs into an empty paragraph keeps the first pasted paragraph's style (headings, lists).
    const target = getParagraph(ed.doc, at.para);
    const adopt =
      blocks.length > 1 && first.type === 'p' && target.inlines.length === 0 && Object.keys(first.props).length
        ? setParagraphProps(ed.doc, [target.id], { ...first.props, rPr: target.props.rPr ?? null })
        : null;
    ed.apply(combine(cleared, adopt, insertBlocksAt(ed.doc, at, blocks)), { label: 'Paste' });
  }
}
