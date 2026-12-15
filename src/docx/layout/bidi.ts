/**
 * Bidirectional text, at token granularity (words, space runs, tabs, labels): a compact take on the Unicode
 * Bidirectional Algorithm for one line — strong types from the first strong character of a token, weak rules for
 * numbers (W2, W3, W7), neutrals between strong types (N1/N2), implicit levels (I1/I2), trailing whitespace at the
 * paragraph level (L1) and reordering (L2). Explicit embeddings/isolates are not supported.
 */

/** Bidi classes used here (S = segment separator, i.e. a tab: always at the paragraph level). */
export const BC = { L: 0, R: 1, AL: 2, EN: 3, AN: 4, N: 5, S: 6 } as const;
export type BC = (typeof BC)[keyof typeof BC];

/** Class of one UTF-16 code unit. */
export function charClass(c: number): BC {
  if (c >= 0x30 && c <= 0x39) return BC.EN;
  if (c < 0x0590) {
    if ((c >= 0x41 && c <= 0x5a) || (c >= 0x61 && c <= 0x7a)) return BC.L;
    if (c >= 0xc0 && c !== 0xd7 && c !== 0xf7) return BC.L;
    if (c === 0xaa || c === 0xb5 || c === 0xba) return BC.L;
    return BC.N;
  }
  if (c <= 0x05ff) return BC.R;
  if (c <= 0x06ff) {
    if (c >= 0x0660 && c <= 0x0669) return BC.AN;
    if (c >= 0x06f0 && c <= 0x06f9) return BC.EN;
    if (c === 0x060c || c === 0x061b || c === 0x061f) return BC.N; // Arabic comma, semicolon, question mark
    return BC.AL;
  }
  if (c <= 0x08ff) return c <= 0x07bf || c >= 0x0860 ? BC.AL : BC.R;
  if (c >= 0x2000 && c <= 0x206f) {
    if (c === 0x200e) return BC.L;
    if (c === 0x200f) return BC.R;
    return BC.N;
  }
  if (c >= 0x3000 && c <= 0x303f) return BC.N;
  if (c >= 0xfb1d && c <= 0xfb4f) return BC.R;
  if (c >= 0xfb50 && c <= 0xfdff) return BC.AL;
  if (c >= 0xfe70 && c <= 0xfeff) return BC.AL;
  if (c >= 0xff10 && c <= 0xff19) return BC.EN;
  if (c >= 0xff01 && c <= 0xff20) return BC.N;
  return BC.L;
}

/** True when a code unit starts right-to-left text (Hebrew, Arabic, Syriac, Thaana, N'Ko, presentation forms). */
export function isRtlChar(c: number): boolean {
  return (c >= 0x0590 && c <= 0x08ff) || (c >= 0xfb1d && c <= 0xfdff) || (c >= 0xfe70 && c <= 0xfeff) || c === 0x200f;
}

/** Class of a token's text: its first strong character, else numbers, else neutral. */
export function textClass(text: string): BC {
  let weak: BC = BC.N;
  for (let i = 0; i < text.length; i++) {
    const k = charClass(text.charCodeAt(i));
    if (k === BC.L || k === BC.R || k === BC.AL) return k;
    if (weak === BC.N && (k === BC.EN || k === BC.AN)) weak = k;
  }
  return weak;
}

/**
 * Embedding levels for a line of tokens with classes `cls` at paragraph level `base` (0 = LTR, 1 = RTL).
 * `trailing` = index from which tokens are trailing whitespace (L1: they take the paragraph level).
 */
export function resolveLevels(cls: BC[], base: 0 | 1, trailing = cls.length): number[] {
  const n = cls.length;
  const t = cls.slice();
  const sos: BC = base ? BC.R : BC.L;
  // W2 (EN after AL is AN), W3 (AL is R), W7 (EN after L is L).
  let strong: BC = sos;
  for (let i = 0; i < n; i++) {
    const k = t[i];
    if (k === BC.L || k === BC.R || k === BC.AL) strong = k;
    else if (k === BC.EN) {
      if (strong === BC.AL) t[i] = BC.AN;
      else if (strong === BC.L) t[i] = BC.L;
    }
  }
  for (let i = 0; i < n; i++) if (t[i] === BC.AL) t[i] = BC.R;
  // N1/N2: neutrals between two strong types of the same direction take it (numbers count as R), else base.
  const dirOf = (k: BC): BC | null => (k === BC.L ? BC.L : k === BC.R || k === BC.EN || k === BC.AN ? BC.R : null);
  for (let i = 0; i < n; ) {
    if (t[i] !== BC.N) {
      i++;
      continue;
    }
    let j = i;
    while (j < n && t[j] === BC.N) j++;
    const before = i > 0 ? dirOf(t[i - 1]) : sos;
    const after = j < n ? dirOf(t[j]) : sos;
    const d = before !== null && before === after ? before : sos;
    for (let k = i; k < j; k++) t[k] = d;
    i = j;
  }
  // I1/I2 and L1.
  const levels = new Array<number>(n);
  for (let i = 0; i < n; i++) {
    const k = t[i];
    if (k === BC.S || i >= trailing) levels[i] = base;
    else if (base === 0) levels[i] = k === BC.R ? 1 : k === BC.EN || k === BC.AN ? 2 : 0;
    else levels[i] = k === BC.L || k === BC.EN || k === BC.AN ? 2 : 1;
  }
  return levels;
}

/** Visual order (L2): indices of `levels` from left to right. */
export function visualOrder(levels: number[]): number[] {
  const n = levels.length;
  const order = Array.from({ length: n }, (_, i) => i);
  let max = 0;
  let minOdd = Infinity;
  for (const l of levels) {
    if (l > max) max = l;
    if (l % 2 === 1 && l < minOdd) minOdd = l;
  }
  if (minOdd === Infinity) return order;
  for (let lvl = max; lvl >= minOdd; lvl--) {
    for (let i = 0; i < n; ) {
      if (levels[order[i]] < lvl) {
        i++;
        continue;
      }
      let j = i;
      while (j < n && levels[order[j]] >= lvl) j++;
      for (let a = i, b = j - 1; a < b; a++, b--) {
        const tmp = order[a];
        order[a] = order[b];
        order[b] = tmp;
      }
      i = j;
    }
  }
  return order;
}
