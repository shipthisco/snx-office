/**
 * Reference rewriting on formula text: row/column insert & delete, sheet rename, copy/fill translation.
 * Works on tokens and splices only the reference tokens that change, so the rest of the formula text
 * (spacing, number spelling, function-name case) is preserved.
 */
import { MAX_COLS, MAX_ROWS, formatRef, quoteSheet, type RefSpec } from './refs';
import { tokenize, type Token } from './tokenizer';

type RefReplacer = (spec: RefSpec) => RefSpec | 'REF' | null;

/** Apply fn to each reference token. fn returns a new spec, 'REF' for #REF!, or null to keep it. */
export function rewriteRefs(text: string, fn: RefReplacer): string {
  const hasEq = text.charCodeAt(0) === 61;
  const src = hasEq ? text.slice(1) : text;
  let toks: Token[];
  try {
    toks = tokenize(src);
  } catch {
    return text;
  }
  let out = '';
  let last = 0;
  for (const t of toks) {
    if (t.type !== 'ref' || !t.ref) continue;
    const r = fn(t.ref);
    if (r === null) continue;
    const replacement = r === 'REF' ? (t.ref.sheet !== null ? quoteSheet(t.ref.sheet) + '!#REF!' : '#REF!') : formatRef(r);
    out += src.slice(last, t.start) + replacement;
    last = t.end;
  }
  if (last === 0) return text;
  return (hasEq ? '=' : '') + out + src.slice(last);
}

function sameSheet(a: string, b: string): boolean {
  return a === b || a.toLowerCase() === b.toLowerCase();
}

/**
 * Where an index ends up after inserting (count > 0) or deleting (count < 0) at `index`; null if deleted.
 */
export function shiftIndex(pos: number, index: number, count: number): number | null {
  if (count > 0) return pos >= index ? pos + count : pos;
  const end = index - count - 1;
  if (pos < index) return pos;
  if (pos > end) return pos + count;
  return null;
}

function shiftSpan(a: number, b: number, index: number, count: number, max: number): [number, number] | null {
  if (count > 0) {
    const na = a >= index ? a + count : a;
    const nb = b >= index ? b + count : b;
    if (nb >= max) return null;
    return [na, nb];
  }
  const d = -count;
  const end = index + d - 1;
  if (a >= index && b <= end) return null;
  const na = a < index ? a : a > end ? a - d : index;
  const nb = b < index ? b : b > end ? b - d : index - 1;
  return [na, nb];
}

/** Shift one reference spec. Returns null when unchanged. */
export function shiftSpec(spec: RefSpec, axis: 'row' | 'col', index: number, count: number): RefSpec | 'REF' | null {
  if (axis === 'row') {
    if (spec.kind === 'cols') return null;
    const s = shiftSpan(spec.r1, spec.r2, index, count, MAX_ROWS);
    if (!s) return 'REF';
    if (s[0] === spec.r1 && s[1] === spec.r2) return null;
    return { ...spec, r1: s[0], r2: s[1] };
  }
  if (spec.kind === 'rows') return null;
  const s = shiftSpan(spec.c1, spec.c2, index, count, MAX_COLS);
  if (!s) return 'REF';
  if (s[0] === spec.c1 && s[1] === spec.c2) return null;
  return { ...spec, c1: s[0], c2: s[1] };
}

/**
 * Rewrite a formula located on `formulaSheet` for an insert/delete of rows/cols on `targetSheet`.
 * Returns the (possibly unchanged) text.
 */
export function shiftFormula(
  text: string,
  formulaSheet: string,
  targetSheet: string,
  axis: 'row' | 'col',
  index: number,
  count: number,
): string {
  const local = sameSheet(formulaSheet, targetSheet);
  return rewriteRefs(text, (spec) => {
    if (spec.sheet2 !== undefined) return null;
    const onTarget = spec.sheet === null ? local : sameSheet(spec.sheet, targetSheet);
    return onTarget ? shiftSpec(spec, axis, index, count) : null;
  });
}

/** Replace sheet name oldName (case-insensitive) with newName in references. */
export function renameSheetInFormula(text: string, oldName: string, newName: string): string {
  return rewriteRefs(text, (spec) => {
    let changed = false;
    const next: RefSpec = { ...spec };
    if (spec.sheet !== null && sameSheet(spec.sheet, oldName)) {
      next.sheet = newName;
      changed = true;
    }
    if (spec.sheet2 !== undefined && sameSheet(spec.sheet2, oldName)) {
      next.sheet2 = newName;
      changed = true;
    }
    return changed ? next : null;
  });
}

/** Move relative parts of every reference by (dr, dc); out-of-sheet references become #REF!. */
export function translateFormulaBy(text: string, dr: number, dc: number): string {
  if (dr === 0 && dc === 0) return text;
  return rewriteRefs(text, (spec) => {
    const next: RefSpec = { ...spec };
    if (spec.kind !== 'cols') {
      if (!spec.ar1) next.r1 += dr;
      if (!spec.ar2) next.r2 += dr;
    }
    if (spec.kind !== 'rows') {
      if (!spec.ac1) next.c1 += dc;
      if (!spec.ac2) next.c2 += dc;
    }
    if (next.r1 < 0 || next.r2 < 0 || next.c1 < 0 || next.c2 < 0) return 'REF';
    if (next.r1 >= MAX_ROWS || next.r2 >= MAX_ROWS || next.c1 >= MAX_COLS || next.c2 >= MAX_COLS) return 'REF';
    if (next.r1 > next.r2) {
      [next.r1, next.r2] = [next.r2, next.r1];
      [next.ar1, next.ar2] = [next.ar2, next.ar1];
    }
    if (next.c1 > next.c2) {
      [next.c1, next.c2] = [next.c2, next.c1];
      [next.ac1, next.ac2] = [next.ac2, next.ac1];
    }
    if (next.r1 === spec.r1 && next.r2 === spec.r2 && next.c1 === spec.c1 && next.c2 === spec.c2) return null;
    return next;
  });
}

/**
 * Cut & paste of the block `src` on `srcSheet` moved by (dr, dc) onto `destSheet`: references that lie
 * entirely inside the block follow it (like Excel); everything else keeps pointing where it did.
 * `formulaSheet` is where the formula lived, `newFormulaSheet` where it lives now (they differ only for the
 * moved formulas themselves when pasting onto another sheet).
 */
export function moveRefsInFormula(
  text: string,
  formulaSheet: string,
  newFormulaSheet: string,
  srcSheet: string,
  src: { r1: number; c1: number; r2: number; c2: number },
  destSheet: string,
  dr: number,
  dc: number,
): string {
  return rewriteRefs(text, (spec) => {
    if (spec.sheet2 !== undefined) return null;
    const target = spec.sheet ?? formulaSheet;
    const inside =
      spec.kind !== 'rows' && spec.kind !== 'cols' && sameSheet(target, srcSheet) &&
      spec.r1 >= src.r1 && spec.r2 <= src.r2 && spec.c1 >= src.c1 && spec.c2 <= src.c2;
    const newTarget = inside ? destSheet : target;
    let sheet: string | null;
    if (spec.sheet === null && sameSheet(newTarget, newFormulaSheet)) sheet = null;
    else if (spec.sheet !== null && sameSheet(spec.sheet, newTarget)) sheet = spec.sheet;
    else sheet = newTarget;
    if (!inside && sheet === spec.sheet) return null;
    const next: RefSpec = { ...spec, sheet };
    if (inside) {
      next.r1 += dr;
      next.r2 += dr;
      next.c1 += dc;
      next.c2 += dc;
      if (next.r1 < 0 || next.c1 < 0 || next.r2 >= MAX_ROWS || next.c2 >= MAX_COLS) return 'REF';
    }
    return next;
  });
}
