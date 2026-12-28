/**
 * Paragraph → measured tokens. A token is the unit of line breaking: a word piece, a run of spaces, a tab, an
 * object (image, field), a break, or the list label. Words are measured whole (cached per font + text), so a
 * re-layout of an edited paragraph costs a handful of map lookups per word.
 */
import { isRtlChar } from './bidi';
import { floatSpec } from './floats';
import type { FieldInline, ImageInline, Inline, ResolvedRun, RunProps, StyleContext, StyleResolver } from '../model';
import { emuToPx, halfPtToPx, plainText } from '../model';
import { revisionAuthor } from '../io/xml-scan';
import type { FontSpec } from './types';
import type { Measurer } from './measure';

export type TokenKind = 'text' | 'space' | 'tab' | 'image' | 'field' | 'break' | 'label';

export interface Token {
  kind: TokenKind;
  start: number;
  end: number;
  text: string;
  w: number;
  font: FontSpec;
  run: ResolvedRun;
  shift: number;
  letterSpacing: number;
  /** No break opportunity between the previous token and this one. */
  glue: boolean;
  /** Line metric contributions, px. */
  asc: number;
  desc: number;
  gap: number;
  img?: ImageInline;
  field?: FieldInline;
  pageField?: 'PAGE' | 'NUMPAGES' | 'SECTIONPAGES';
  href?: string;
  rev?: 'ins' | 'del';
  /** The tracked change is by someone other than the author whose edits are tracked. */
  theirs?: boolean;
  /** Footnote/endnote reference ('f:<id>'). */
  note?: string;
  brk?: 'line' | 'page' | 'column';
  /** Label tokens: alignment of the number (left/center/right). */
  jc?: string;
  /** Image height, px. */
  h?: number;
  /** Tab leader of the stop a tab token resolved to (set by line breaking). */
  leader?: string;
  /** A break opportunity follows this token (after a hyphen, CJK character). */
  brkAfter?: boolean;
  /** Anchored (floating) picture: zero width, placed by the paginator. */
  float?: boolean;
}

export interface TokenEnv {
  resolver: StyleResolver;
  measurer: Measurer;
  styleId: string;
  ctx?: StyleContext;
  trackAs?: string;
}

const CJK = /[⺀-鿿가-힯豈-﫿＀-￯　-〿]/;

export function isCjk(ch: string): boolean {
  return CJK.test(ch);
}

/** Font, size and baseline shift for a resolved run. */
export function runFont(m: Measurer, r: ResolvedRun, sample = '', complex = false): { font: FontSpec; shift: number; caps: boolean } {
  // Complex-script text (right-to-left runs, Arabic/Hebrew) uses the cs font, size and bold/italic.
  const cs = complex || r.rtl;
  let size = halfPtToPx(cs ? (r.props.szCs ?? r.sz) : r.sz);
  let shift = r.position ? halfPtToPx(r.position) : 0;
  if (r.vertAlign === 'superscript') {
    shift += size * 0.33;
    size *= 0.65;
  } else if (r.vertAlign === 'subscript') {
    shift -= size * 0.14;
    size *= 0.65;
  }
  if (r.smallCaps && !r.caps) size *= 0.8;
  const family = cs ? r.fontCs : sample && CJK.test(sample) ? r.fontEastAsia : r.font;
  const bold = cs ? r.bold || !!r.props.bCs : r.bold;
  const italic = cs ? r.italic || !!r.props.iCs : r.italic;
  return { font: m.font(family || 'Calibri', size, bold, italic), shift, caps: r.caps || r.smallCaps };
}

function fieldKind(instr: string): 'PAGE' | 'NUMPAGES' | 'SECTIONPAGES' | undefined {
  const w = instr.trim().split(/\s+/)[0]?.toUpperCase();
  return w === 'PAGE' || w === 'NUMPAGES' || w === 'SECTIONPAGES' ? w : undefined;
}

function hyperlinkFieldUrl(instr: string): string | undefined {
  const m = /^\s*HYPERLINK\s+(?:\\l\s+)?"([^"]*)"/i.exec(instr);
  return m ? m[1] : undefined;
}

interface WalkState {
  off: number;
  /** Right-to-left text seen. */
  rtl: boolean;
  href?: string;
  rev?: 'ins' | 'del';
  theirs?: boolean;
}

/** Tokenize a paragraph's inlines. */
/** Tokenize a paragraph's inlines. `info.rtl` is set when the text has right-to-left characters or runs. */
export function tokenize(inlines: Inline[], env: TokenEnv, info?: { rtl: boolean }): Token[] {
  const out: Token[] = [];
  const st: WalkState = { off: 0, rtl: false };
  walk(inlines, env, out, st);
  if (info) info.rtl = st.rtl;
  return out;
}

function runOf(env: TokenEnv, props: RunProps | undefined): ResolvedRun {
  return env.resolver.run(props, env.styleId, env.ctx);
}

function base(kind: TokenKind, start: number, end: number, run: ResolvedRun, font: FontSpec, shift: number, st: WalkState): Token {
  return {
    kind, start, end, text: '', w: 0, font, run, shift, letterSpacing: 0, glue: false,
    asc: font.ascent + Math.max(0, shift), desc: font.descent + Math.max(0, -shift), gap: Math.max(0, font.lineHeight - font.ascent - font.descent),
    href: st.href, rev: st.rev, theirs: st.theirs,
  };
}

function walk(list: Inline[], env: TokenEnv, out: Token[], st: WalkState): void {
  const m = env.measurer;
  for (const i of list) {
    switch (i.type) {
      case 'text': {
        const run = runOf(env, i.props);
        if (run.vanish) {
          st.off += i.text.length;
          break;
        }
        pushText(i.text, run, env, out, st);
        break;
      }
      case 'raw': {
        if (!i.text) break;
        const run = runOf(env, i.props);
        const n0 = out.length;
        if (!run.vanish) pushText(i.text, run, env, out, st);
        else st.off += i.text.length;
        if (i.note) for (let k = n0; k < out.length; k++) out[k].note = i.note;
        break;
      }
      case 'tab': {
        const run = runOf(env, i.props);
        const { font, shift } = runFont(m, run);
        out.push(base('tab', st.off, st.off + 1, run, font, shift, st));
        st.off += 1;
        break;
      }
      case 'break': {
        const run = runOf(env, i.props);
        const { font, shift } = runFont(m, run);
        const t = base('break', st.off, st.off + 1, run, font, shift, st);
        t.brk = i.kind;
        out.push(t);
        st.off += 1;
        break;
      }
      case 'image': {
        const run = runOf(env, i.props);
        const { font } = runFont(m, run);
        const t = base('image', st.off, st.off + 1, run, font, 0, st);
        t.img = i;
        // Floating pictures (outside table cells) take no room in the line; the paginator places them.
        if (!env.ctx && floatSpec(i)) {
          t.float = true;
          t.w = t.h = t.asc = t.desc = t.gap = 0;
          out.push(t);
          st.off += 1;
          break;
        }
        t.w = emuToPx(i.cx);
        t.h = emuToPx(i.cy);
        t.asc = t.h;
        t.desc = 0;
        t.gap = 0;
        out.push(t);
        st.off += 1;
        break;
      }
      case 'field': {
        const firstText = findTextProps(i.result);
        const run = runOf(env, firstText ?? i.props);
        const kind = fieldKind(i.instr);
        let text = plainText(i.result).replace(/[\r\n\t]+/g, ' ');
        if (kind && !text) text = '1';
        const { font, shift, caps } = runFont(m, run, text);
        if (caps) text = text.toUpperCase();
        const t = base('field', st.off, st.off + 1, run, font, shift, st);
        t.field = i;
        t.pageField = kind;
        t.text = text;
        // Reserve room for multi-digit page numbers so pagination does not depend on the page count.
        t.w = m.width(font, kind ? text.replace(/./g, '0').padEnd(Math.max(text.length, 2), '0') : text);
        const url = hyperlinkFieldUrl(i.instr);
        if (url !== undefined) t.href = url;
        out.push(t);
        st.off += 1;
        break;
      }
      case 'hyperlink': {
        const prev = st.href;
        st.href = i.url ?? (i.anchor ? '#' + i.anchor : prev);
        walk(i.children, env, out, st);
        st.href = prev;
        break;
      }
      case 'wrap': {
        const { rev, theirs } = st;
        const kind = i.tag === 'w:del' || i.tag === 'w:moveFrom' ? 'del' : i.tag === 'w:ins' || i.tag === 'w:moveTo' ? 'ins' : undefined;
        if (kind) st.rev = kind;
        if (kind && env.trackAs) st.theirs = revisionAuthor(i.before) !== env.trackAs;
        walk(i.children, env, out, st);
        st.rev = rev;
        st.theirs = theirs;
        break;
      }
      default:
        break;
    }
  }
}

function findTextProps(list: Inline[]): RunProps | undefined {
  for (const i of list) {
    if (i.type === 'text') return i.props;
    if ((i.type === 'hyperlink' || i.type === 'wrap') && i.children.length) {
      const p = findTextProps(i.children);
      if (p) return p;
    }
  }
  return undefined;
}

/**
 * Tokens of plain text of one top-level text run starting at paragraph offset `off` (for incremental
 * re-tokenization); `prev` is the token before it (glue). Returns whether right-to-left text was seen.
 */
export function tokenizeRunText(text: string, props: RunProps | undefined, env: TokenEnv, off: number, prev: Token | undefined, out: Token[]): boolean {
  const st: WalkState = { off, rtl: false };
  const n0 = out.length;
  if (prev) out.push(prev);
  pushText(text, runOf(env, props), env, out, st);
  if (prev) out.splice(n0, 1);
  return st.rtl;
}

/** Glue of a token after `prev` (as pushText computes it). */
export function glueAfter(t: Token, prev: Token | undefined): boolean {
  return t.kind === 'text' && !!prev && prev.kind === 'text' && !prev.brkAfter && !cjkAt(t.text, 0);
}

/** CJK test on one UTF-16 unit; every CJK range starts at U+2E80, so most text skips the regex. */
function cjkAt(text: string, i: number): boolean {
  return text.charCodeAt(i) >= 0x2e80 && CJK.test(text[i]);
}

/** Split text into word pieces, space runs and single CJK characters. */
function pushText(text: string, run: ResolvedRun, env: TokenEnv, out: Token[], st: WalkState): void {
  const m = env.measurer;
  const ls = run.spacing ? run.spacing / 15 : 0;
  // The font depends only on the run and on whether the piece is CJK: look it up once per run, not per word.
  const latin = runFont(m, run);
  let cjkFont: ReturnType<typeof runFont> | null = null;
  let csFont: ReturnType<typeof runFont> | null = null;
  if (run.rtl) st.rtl = true;
  let i = 0;
  const n = text.length;
  while (i < n) {
    const c = text.charCodeAt(i);
    let j = i + 1;
    let kind: TokenKind = 'text';
    let breakAfterPiece = false;
    let cjk = false;
    const rtlPiece = c >= 0x0590 && isRtlChar(c);
    if (rtlPiece) st.rtl = true;
    if (c === 32) {
      kind = 'space';
      while (j < n && text.charCodeAt(j) === 32) j++;
    } else if (cjkAt(text, i)) {
      breakAfterPiece = true;
      cjk = true;
    } else {
      // A word piece ends after a hyphen/dash/slash, before a space or CJK character.
      // The last character is checked too: the text that follows may be another run's.
      for (;;) {
        const prev = text.charCodeAt(j - 1);
        if (prev === 45 || prev === 0x2010 || prev === 0x2013 || prev === 0x2014 || prev === 0xad || prev === 47) {
          breakAfterPiece = true;
          break;
        }
        if (j === n) break;
        const d = text.charCodeAt(j);
        if (d === 32 || cjkAt(text, j)) break;
        j++;
      }
    }
    const piece = text.slice(i, j);
    const { font, shift, caps } = cjk ? (cjkFont ??= runFont(m, run, piece)) : rtlPiece ? (csFont ??= runFont(m, run, piece, true)) : latin;
    const shown = caps ? piece.toUpperCase() : piece;
    const t = base(kind, st.off + i, st.off + j, run, font, shift, st);
    t.text = shown;
    t.letterSpacing = ls;
    t.w = m.width(font, shown) + ls * shown.length;
    const prev = out[out.length - 1];
    t.glue = kind === 'text' && !cjk && !!prev && prev.kind === 'text' && !prev.brkAfter;
    if (breakAfterPiece) t.brkAfter = true;
    out.push(t);
    i = j;
  }
  st.off += n;
}

/** Split a text token at character k (for words wider than the line). */
export function splitToken(t: Token, k: number, m: Measurer): [Token, Token] {
  const a = { ...t, text: t.text.slice(0, k), end: t.start + k };
  const b = { ...t, text: t.text.slice(k), start: t.start + k, glue: false };
  a.w = m.width(t.font, a.text) + t.letterSpacing * a.text.length;
  b.w = m.width(t.font, b.text) + t.letterSpacing * b.text.length;
  return [a, b];
}
