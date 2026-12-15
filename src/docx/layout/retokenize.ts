/**
 * Incremental tokenization for edits inside one text run of a paragraph (typing, Backspace, Delete): tokens before
 * the edited word are kept, the edited words are re-tokenized and the tokens after them are kept with their offsets
 * shifted. A keystroke in a 30,000-word paragraph re-measures a word or two instead of every word.
 */
import type { Inline, Paragraph, ResolvedPara } from '../model';
import { inlineLength } from '../model';
import { glueAfter, tokenize, tokenizeRunText, type Token, type TokenEnv } from './tokens';

interface Entry {
  inlines: Inline[];
  tokens: Token[];
  rtl: boolean;
  rp: ResolvedPara;
  key: string;
}

/** Paragraphs shorter than this are simply re-tokenized. */
const MIN_TOKENS = 200;

const boundary = (t: Token): boolean => t.kind === 'space' || !!t.brkAfter;

/** First index in [lo, hi) whose token starts at or after `off`. */
function firstAtOrAfter(ts: Token[], lo: number, hi: number, off: number): number {
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (ts[mid].start < off) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

export class TokenCache {
  private entries = new WeakMap<Paragraph, Entry>();

  clear(): void {
    this.entries = new WeakMap();
  }

  /** Tokens of `p` (do not mutate the returned array: copy it before line breaking). */
  tokens(p: Paragraph, env: TokenEnv, rp: ResolvedPara, key: string, info: { rtl: boolean }): Token[] {
    const prev = this.entries.get(p);
    if (prev && prev.inlines === p.inlines) {
      info.rtl = prev.rtl;
      if (prev.rp === rp && prev.key === key) return prev.tokens;
    }
    const inc = prev && prev.rp === rp && prev.key === key ? this.incremental(prev, p.inlines, env, info) : null;
    const tokens = inc ?? tokenize(p.inlines, env, info);
    if (tokens.length >= MIN_TOKENS || inc) this.entries.set(p, { inlines: p.inlines, tokens, rtl: info.rtl, rp, key });
    else this.entries.delete(p);
    return tokens;
  }

  private incremental(prev: Entry, inlines: Inline[], env: TokenEnv, info: { rtl: boolean }): Token[] | null {
    const a = prev.inlines;
    if (a.length !== inlines.length) return null;
    // Exactly one top-level text run changed, with the same formatting.
    let c = -1;
    let offC = 0;
    let off = 0;
    for (let i = 0; i < a.length; i++) {
      const x = a[i];
      const y = inlines[i];
      if (x !== y) {
        if (c >= 0 || x.type !== 'text' || y.type !== 'text' || x.props !== y.props) return null;
        c = i;
        offC = off;
      }
      off += inlineLength(x);
    }
    if (c < 0) return null;
    const x = a[c];
    const y = inlines[c];
    if (x.type !== 'text' || y.type !== 'text') return null;
    const A = x.text;
    const B = y.text;
    const props = y.props;
    if (env.resolver.run(props, env.styleId, env.ctx).vanish) return null;
    let p0 = 0;
    const max = Math.min(A.length, B.length);
    while (p0 < max && A.charCodeAt(p0) === B.charCodeAt(p0)) p0++;
    let s0 = 0;
    while (s0 < max - p0 && A.charCodeAt(A.length - 1 - s0) === B.charCodeAt(B.length - 1 - s0)) s0++;
    const delta = B.length - A.length;
    const changeStart = offC + p0;
    const oldChangeEnd = offC + A.length - s0;
    const T = prev.tokens;
    const lo = firstAtOrAfter(T, 0, T.length, offC);
    const hi = firstAtOrAfter(T, lo, T.length, offC + A.length);
    if (lo >= hi) return null;
    // Restart at the start of the word holding the change (after a boundary that ends strictly before it).
    let i0 = Math.max(lo, firstAtOrAfter(T, lo, hi, changeStart + 1) - 1);
    while (i0 > lo && !(boundary(T[i0 - 1]) && T[i0 - 1].end < changeStart)) i0--;
    // Resume at a token that starts a fresh piece after the change.
    let j0 = firstAtOrAfter(T, i0, hi, oldChangeEnd + 1);
    while (j0 < hi && !(T[j0].kind === 'space' || (j0 > 0 && T[j0 - 1].brkAfter && T[j0 - 1].start > oldChangeEnd))) j0++;
    const S = T[i0].start;
    const E = (j0 < hi ? T[j0].start : offC + A.length) + delta;
    const mid: Token[] = [];
    const rtl = tokenizeRunText(B.slice(S - offC, E - offC), props, env, S, i0 > 0 ? T[i0 - 1] : undefined, mid);
    info.rtl = prev.rtl || rtl;
    // The old array is replaced: shift the kept tail in place.
    if (delta) {
      for (let k = j0; k < T.length; k++) {
        T[k].start += delta;
        T[k].end += delta;
      }
    }
    const out = T.slice(0, i0);
    for (const t of mid) out.push(t);
    const last = out[out.length - 1];
    if (j0 < T.length) {
      const t = T[j0];
      const g = glueAfter(t, last);
      out.push(g === t.glue ? t : { ...t, glue: g });
      for (let k = j0 + 1; k < T.length; k++) out.push(T[k]);
    }
    return out;
  }
}
