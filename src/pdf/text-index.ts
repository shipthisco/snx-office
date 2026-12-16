/**
 * Per-page searchable text. Pure: builds a normalised string from pdf.js text items with a map back
 * to (item, offset) so hits can be highlighted on the text layer, whose spans are 1:1 with the items.
 *
 * Normalisation: ligatures unfolded (ﬁ → fi), runs of whitespace collapsed to one space, soft hyphens
 * dropped, a line break right after a hyphen dropped (so "ship-\nment" still matches "ship-ment").
 */

export interface TextItemLike {
  str: string;
  hasEOL?: boolean;
}

export interface PageText {
  /** Items concatenated; '\n' appended after items with hasEOL. */
  raw: string;
  /** Start offset of each item in `raw`. */
  itemStarts: Int32Array;
  norm: string;
  /** `norm` lower-cased char by char (same length, same mapping). */
  lower: string;
  /** For each char of `norm`, its index in `raw`. */
  toRaw: Int32Array;
}

export interface TextPos {
  item: number;
  offset: number;
}

export interface PageMatch {
  page: number;
  /** Inclusive start, exclusive end, in item coordinates. */
  start: TextPos;
  end: TextPos;
}

export interface FindOptions {
  caseSensitive?: boolean;
  wholeWord?: boolean;
}

const LIGATURES: Record<string, string> = {
  '\uFB00': 'ff',
  '\uFB01': 'fi',
  '\uFB02': 'fl',
  '\uFB03': 'ffi',
  '\uFB04': 'ffl',
  '\uFB05': 'st',
  '\uFB06': 'st',
};

const WS = /[\s\u00A0\u2000-\u200B\u2028\u2029\u3000]/;
const WORD = /[\p{L}\p{N}_]/u;

function lowerChar(c: string): string {
  const l = c.toLowerCase();
  return l.length === c.length ? l : c;
}

/** Normalise a string, producing the per-output-char source index map. */
export function normalize(raw: string): { norm: string; lower: string; toRaw: Int32Array } {
  const out: string[] = [];
  const low: string[] = [];
  const map: number[] = [];
  let lastSpace = true; // trims leading whitespace
  for (let i = 0; i < raw.length; i++) {
    const c = raw[i];
    if (c === '\u00AD') continue;
    if (c === '\n' && i > 0 && raw[i - 1] === '-') continue;
    if (WS.test(c)) {
      if (!lastSpace) {
        out.push(' ');
        low.push(' ');
        map.push(i);
        lastSpace = true;
      }
      continue;
    }
    lastSpace = false;
    const lig = LIGATURES[c];
    if (lig) {
      for (const ch of lig) {
        out.push(ch);
        low.push(ch);
        map.push(i);
      }
      continue;
    }
    out.push(c);
    low.push(lowerChar(c));
    map.push(i);
  }
  return { norm: out.join(''), lower: low.join(''), toRaw: Int32Array.from(map) };
}

export function buildPageText(items: readonly TextItemLike[]): PageText {
  const starts = new Int32Array(items.length);
  let raw = '';
  const parts: string[] = [];
  let len = 0;
  for (let i = 0; i < items.length; i++) {
    starts[i] = len;
    const s = items[i].str ?? '';
    parts.push(s);
    len += s.length;
    if (items[i].hasEOL) {
      parts.push('\n');
      len += 1;
    }
  }
  raw = parts.join('');
  const n = normalize(raw);
  return { raw, itemStarts: starts, ...n };
}

/** Normalised query; empty string means "nothing to search". */
export function normalizeQuery(q: string, caseSensitive: boolean): string {
  const n = normalize(q);
  const s = caseSensitive ? n.norm : n.lower;
  return s.endsWith(' ') ? s.slice(0, -1) : s;
}

/** Map a raw offset to the item containing it (binary search). */
export function rawToItem(pt: PageText, raw: number): TextPos {
  const st = pt.itemStarts;
  let lo = 0;
  let hi = st.length - 1;
  let ans = 0;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    if (st[mid] <= raw) {
      ans = mid;
      lo = mid + 1;
    } else hi = mid - 1;
  }
  // Several empty items can share a start; prefer the last one that actually contains `raw`.
  return { item: ans, offset: raw - st[ans] };
}

/** All hits of an already-normalised query on one page, in reading order. */
export function findInPage(pt: PageText, page: number, query: string, opts: FindOptions = {}): PageMatch[] {
  const out: PageMatch[] = [];
  if (!query) return out;
  const hay = opts.caseSensitive ? pt.norm : pt.lower;
  let from = 0;
  for (;;) {
    const s = hay.indexOf(query, from);
    if (s < 0) break;
    const e = s + query.length; // exclusive, in norm coordinates
    from = s + 1;
    if (opts.wholeWord) {
      if (s > 0 && WORD.test(hay[s - 1]) && WORD.test(hay[s])) continue;
      if (e < hay.length && WORD.test(hay[e]) && WORD.test(hay[e - 1])) continue;
    }
    const rs = pt.toRaw[s];
    const re = pt.toRaw[e - 1];
    const start = rawToItem(pt, rs);
    const endIncl = rawToItem(pt, re);
    out.push({ page, start, end: { item: endIncl.item, offset: endIncl.offset + 1 } });
    from = e; // non-overlapping hits, as office apps count them
  }
  return out;
}

export interface Segment {
  from: number;
  to: number;
  /** Index of the match in the list that was passed in. */
  match: number;
}

/**
 * Split matches into per-item [from, to) segments for highlighting. `itemLen(i)` is the length of item i's string.
 * Segments are sorted within each item.
 */
export function segmentsByItem(matches: readonly PageMatch[], itemLen: (i: number) => number): Map<number, Segment[]> {
  const m = new Map<number, Segment[]>();
  matches.forEach((mt, mi) => {
    for (let it = mt.start.item; it <= mt.end.item; it++) {
      const from = it === mt.start.item ? mt.start.offset : 0;
      const to = it === mt.end.item ? Math.min(mt.end.offset, itemLen(it)) : itemLen(it);
      if (to <= from) continue;
      let arr = m.get(it);
      if (!arr) m.set(it, (arr = []));
      arr.push({ from, to, match: mi });
    }
  });
  for (const arr of m.values()) arr.sort((a, b) => a.from - b.from);
  return m;
}
