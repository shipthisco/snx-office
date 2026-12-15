/**
 * Formula editing assistance (pure): colour references in the text being edited, find where a
 * clicked/arrowed reference may be inserted, cycle $ absolutes (F4), find the function and argument
 * the caret is in (signature hint) and the identifier being typed (autocomplete).
 */
import { tokenize, FormulaSyntaxError, type Token } from '../../formula/tokenizer';
import { cellRef, type Range } from '../model';

export const REF_COLORS = ['#1a73e8', '#d93025', '#8e24aa', '#188038', '#e37400', '#0097a7', '#c2185b', '#5f6368'];

export interface Segment {
  start: number;
  end: number;
  color?: string;
}

export interface RefInfo {
  start: number;
  end: number;
  /** Sheet named in the reference (null = the formula's sheet). */
  sheet: string | null;
  range: Range;
  color: string;
}

/** Tokens of a formula text that starts with '='; tolerant of unfinished input. */
export function formulaTokens(text: string): Token[] {
  if (!text.startsWith('=')) return [];
  const body = text.slice(1);
  const shift = (ts: Token[]): Token[] => ts.map((t) => ({ ...t, start: t.start + 1, end: t.end + 1 }));
  try {
    return shift(tokenize(body));
  } catch (e) {
    const pos = e instanceof FormulaSyntaxError ? e.pos : -1;
    if (pos > 0) {
      try {
        return shift(tokenize(body.slice(0, pos)));
      } catch {
        return [];
      }
    }
    return [];
  }
}

/** References in the text, each with a colour (same text = same colour, like Excel). */
export function analyzeRefs(text: string): RefInfo[] {
  const out: RefInfo[] = [];
  const colorOf = new Map<string, string>();
  for (const t of formulaTokens(text)) {
    if (t.type !== 'ref' || !t.ref || t.ref.sheet2 !== undefined) continue;
    const key = text.slice(t.start, t.end).replace(/\$/g, '').toUpperCase();
    let color = colorOf.get(key);
    if (!color) {
      color = REF_COLORS[colorOf.size % REF_COLORS.length]!;
      colorOf.set(key, color);
    }
    const s = t.ref;
    out.push({ start: t.start, end: t.end, sheet: s.sheet, range: { r1: Math.min(s.r1, s.r2), c1: Math.min(s.c1, s.c2), r2: Math.max(s.r1, s.r2), c2: Math.max(s.c1, s.c2) }, color });
  }
  return out;
}

/** Coloured segments covering the whole text (for the editor's mirror layer). */
export function segments(text: string, refs: RefInfo[]): Segment[] {
  const out: Segment[] = [];
  let at = 0;
  for (const r of refs) {
    if (r.start > at) out.push({ start: at, end: r.start });
    out.push({ start: r.start, end: r.end, color: r.color });
    at = r.end;
  }
  if (at < text.length) out.push({ start: at, end: text.length });
  return out;
}

const INSERT_AFTER = new Set(['=', '(', ',', '+', '-', '*', '/', '^', '&', '<', '>', ':', ';', '{', '%']);

/** True when a reference may be inserted at `caret` (after an operator, '(' or ','). */
export function canInsertRef(text: string, caret: number): boolean {
  if (!text.startsWith('=')) return false;
  // Not inside a string literal.
  let quotes = 0;
  for (let i = 0; i < caret; i++) if (text[i] === '"') quotes++;
  if (quotes % 2) return false;
  let i = caret - 1;
  while (i >= 0 && text[i] === ' ') i--;
  if (i < 0) return false;
  // Only at the end of the token run: the char after the caret must not continue an identifier.
  const next = text[caret];
  if (next && /[A-Za-z0-9_$.]/.test(next)) return false;
  return INSERT_AFTER.has(text[i]!);
}

/** The reference token around the caret, if any. */
export function refAt(text: string, caret: number): { start: number; end: number } | null {
  for (const t of formulaTokens(text)) {
    if (t.type === 'ref' && t.start <= caret && caret <= t.end) return { start: t.start, end: t.end };
  }
  return null;
}

/** F4: A1 -> $A$1 -> A$1 -> $A1 -> A1 (applied to both corners of a range). */
export function cycleAbsolute(ref: string): string {
  const bang = ref.lastIndexOf('!');
  const prefix = bang >= 0 ? ref.slice(0, bang + 1) : '';
  const body = bang >= 0 ? ref.slice(bang + 1) : ref;
  const parts = body.split(':');
  const m = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/.exec(parts[0]!);
  if (!m) return ref;
  const state = (m[1] ? 2 : 0) + (m[3] ? 1 : 0); // 0 rel, 3 abs, 1 row-abs, 2 col-abs
  const next = state === 0 ? 3 : state === 3 ? 1 : state === 1 ? 2 : 0;
  const fix = (p: string): string => {
    const k = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(p);
    if (!k) return p;
    return (next & 2 ? '$' : '') + k[1] + (next & 1 ? '$' : '') + k[2];
  };
  return prefix + parts.map(fix).join(':');
}

/** "A1" or "A1:B3" for a range (relative). */
export function rangeText(r: Range): string {
  const a = cellRef(r.r1, r.c1);
  return r.r1 === r.r2 && r.c1 === r.c2 ? a : a + ':' + cellRef(r.r2, r.c2);
}

/** Function call the caret is inside, with the 0-based argument index. */
export function fnContext(text: string, caret: number): { name: string; arg: number } | null {
  const stack: { name: string | null; arg: number }[] = [];
  let pendingFn: string | null = null;
  for (const t of formulaTokens(text)) {
    if (t.start >= caret) break;
    if (t.type === 'func') pendingFn = t.text.toUpperCase().replace(/^_XLFN\./, '');
    else if (t.type === 'lparen') {
      stack.push({ name: pendingFn, arg: 0 });
      pendingFn = null;
    } else {
      pendingFn = null;
      if (t.type === 'rparen') stack.pop();
      else if (t.type === 'comma' && stack.length) stack[stack.length - 1]!.arg++;
    }
  }
  for (let i = stack.length - 1; i >= 0; i--) {
    const s = stack[i]!;
    if (s.name) return { name: s.name, arg: s.arg };
  }
  return null;
}

/** The identifier being typed right before the caret (for function autocomplete). */
export function identBefore(text: string, caret: number): { start: number; prefix: string } | null {
  if (!text.startsWith('=')) return null;
  let i = caret;
  while (i > 1 && /[A-Za-z0-9_.]/.test(text[i - 1]!)) i--;
  const prefix = text.slice(i, caret);
  if (!prefix || !/^[A-Za-z_]/.test(prefix)) return null;
  if (text[caret] && /[A-Za-z0-9_.(]/.test(text[caret]!)) return null;
  // Inside a string literal?
  let quotes = 0;
  for (let k = 0; k < i; k++) if (text[k] === '"') quotes++;
  if (quotes % 2) return null;
  const before = text[i - 1];
  if (before === '!' || before === "'" || before === '$') return null;
  return { start: i, prefix };
}
