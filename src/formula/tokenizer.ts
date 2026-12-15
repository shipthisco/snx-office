/**
 * Formula tokenizer (en-US syntax: ',' separates arguments, ';' separates array rows).
 * Context-free: references (A1, $A$1:B2, A:A, 1:3, 'My Sheet'!A1, Sheet1:Sheet3!A1) are recognised as single
 * tokens, which lets reference rewriting (shift/rename/translate) splice tokens without re-printing the formula.
 */
import type { FormulaErrorCode } from './types';
import { MAX_COLS, MAX_ROWS, lettersToCol, type RefSpec } from './refs';

export type TokenType =
  | 'num'
  | 'str'
  | 'bool'
  | 'err'
  | 'ref'
  | 'name'
  | 'func'
  | 'op'
  | 'lparen'
  | 'rparen'
  | 'comma'
  | 'semi'
  | 'lbrace'
  | 'rbrace';

export interface Token {
  type: TokenType;
  /** Raw source slice [start, end). */
  start: number;
  end: number;
  /** Whitespace precedes this token (the space operator = range intersection). */
  space: boolean;
  /** num value / str value / op symbol / func or name text / err code / bool. */
  text: string;
  num?: number;
  ref?: RefSpec;
}

export class FormulaSyntaxError extends Error {
  constructor(message: string, public readonly pos: number) {
    super(message);
    this.name = 'FormulaSyntaxError';
  }
}

const ERRORS: FormulaErrorCode[] = ['#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!', '#SPILL!', '#CALC!', '#CIRC!'];

const RE_NUM = /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y;
const RE_CELL = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const RE_COLS = /(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})/y;
const RE_ROWS = /(\$?)(\d{1,7}):(\$?)(\d{1,7})/y;
const RE_IDENT = /[A-Za-z_\\À-￿][A-Za-z0-9_.?\\À-￿]*/y;
const RE_SHEET = /([A-Za-z_\\À-￿][A-Za-z0-9_.À-￿]*)(?::([A-Za-z_\\À-￿][A-Za-z0-9_.À-￿]*))?!/y;

function isIdentChar(code: number): boolean {
  return (
    (code >= 48 && code <= 57) || (code >= 65 && code <= 90) || (code >= 97 && code <= 122) || code === 95 || code === 46 || code >= 0xc0
  );
}

/** True when the reference that ended at `end` is not glued to a longer identifier / function call. */
function refBoundary(src: string, end: number): boolean {
  if (end >= src.length) return true;
  const c = src.charCodeAt(end);
  return !(isIdentChar(c) || c === 40 /* ( */ || c === 33 /* ! */ || c === 36 /* $ */);
}

function matchAt(re: RegExp, src: string, pos: number): RegExpExecArray | null {
  re.lastIndex = pos;
  return re.exec(src);
}

interface RefBody {
  end: number;
  spec: Omit<RefSpec, 'sheet' | 'sheet2'>;
}

/** Try to read a reference body (no sheet prefix) at pos. */
function readRefBody(src: string, pos: number): RefBody | null {
  let m = matchAt(RE_CELL, src, pos);
  if (m) {
    const c1 = lettersToCol(m[2]);
    const r1 = parseInt(m[4], 10) - 1;
    if (c1 >= 0 && c1 < MAX_COLS && r1 >= 0 && r1 < MAX_ROWS) {
      const end = pos + m[0].length;
      if (src.charCodeAt(end) === 58 /* : */) {
        const m2 = matchAt(RE_CELL, src, end + 1);
        if (m2) {
          const c2 = lettersToCol(m2[2]);
          const r2 = parseInt(m2[4], 10) - 1;
          const end2 = end + 1 + m2[0].length;
          if (c2 >= 0 && c2 < MAX_COLS && r2 >= 0 && r2 < MAX_ROWS && refBoundary(src, end2)) {
            return {
              end: end2,
              spec: {
                kind: 'area',
                r1: Math.min(r1, r2),
                r2: Math.max(r1, r2),
                c1: Math.min(c1, c2),
                c2: Math.max(c1, c2),
                ar1: (r1 <= r2 ? m[3] : m2[3]) === '$',
                ar2: (r1 <= r2 ? m2[3] : m[3]) === '$',
                ac1: (c1 <= c2 ? m[1] : m2[1]) === '$',
                ac2: (c1 <= c2 ? m2[1] : m[1]) === '$',
              },
            };
          }
        }
      }
      if (refBoundary(src, end)) {
        const ar = m[3] === '$';
        const ac = m[1] === '$';
        return { end, spec: { kind: 'cell', r1, c1, r2: r1, c2: c1, ar1: ar, ac1: ac, ar2: ar, ac2: ac } };
      }
    }
  }
  m = matchAt(RE_COLS, src, pos);
  if (m) {
    const end = pos + m[0].length;
    const a = lettersToCol(m[2]);
    const b = lettersToCol(m[4]);
    if (a >= 0 && b >= 0 && a < MAX_COLS && b < MAX_COLS && refBoundary(src, end)) {
      const lo = a <= b;
      return {
        end,
        spec: {
          kind: 'cols',
          r1: 0,
          r2: MAX_ROWS - 1,
          c1: Math.min(a, b),
          c2: Math.max(a, b),
          ar1: false,
          ar2: false,
          ac1: (lo ? m[1] : m[3]) === '$',
          ac2: (lo ? m[3] : m[1]) === '$',
        },
      };
    }
  }
  m = matchAt(RE_ROWS, src, pos);
  if (m) {
    const end = pos + m[0].length;
    const a = parseInt(m[2], 10) - 1;
    const b = parseInt(m[4], 10) - 1;
    if (a >= 0 && b >= 0 && a < MAX_ROWS && b < MAX_ROWS && refBoundary(src, end) && src.charCodeAt(end) !== 46) {
      const lo = a <= b;
      return {
        end,
        spec: {
          kind: 'rows',
          c1: 0,
          c2: MAX_COLS - 1,
          r1: Math.min(a, b),
          r2: Math.max(a, b),
          ac1: false,
          ac2: false,
          ar1: (lo ? m[1] : m[3]) === '$',
          ar2: (lo ? m[3] : m[1]) === '$',
        },
      };
    }
  }
  return null;
}

export function tokenize(src: string): Token[] {
  const out: Token[] = [];
  const n = src.length;
  let i = 0;
  let space = false;
  const push = (type: TokenType, start: number, end: number, text: string): Token => {
    const t: Token = { type, start, end, space, text };
    out.push(t);
    space = false;
    return t;
  };
  while (i < n) {
    const ch = src.charCodeAt(i);
    // whitespace
    if (ch === 32 || ch === 9 || ch === 10 || ch === 13 || ch === 0xa0) {
      space = true;
      i++;
      continue;
    }
    // string literal
    if (ch === 34) {
      let j = i + 1;
      let s = '';
      for (;;) {
        if (j >= n) throw new FormulaSyntaxError('Unterminated string', i);
        const c = src.charCodeAt(j);
        if (c === 34) {
          if (src.charCodeAt(j + 1) === 34) {
            s += '"';
            j += 2;
            continue;
          }
          break;
        }
        s += src[j];
        j++;
      }
      push('str', i, j + 1, s);
      i = j + 1;
      continue;
    }
    // error literal
    if (ch === 35) {
      const err = ERRORS.find((e) => src.startsWith(e, i) || src.substr(i, e.length).toUpperCase() === e);
      if (!err) throw new FormulaSyntaxError('Unknown error literal', i);
      push('err', i, i + err.length, err);
      i += err.length;
      continue;
    }
    // quoted sheet prefix
    if (ch === 39) {
      let j = i + 1;
      let name = '';
      for (;;) {
        if (j >= n) throw new FormulaSyntaxError('Unterminated sheet name', i);
        if (src.charCodeAt(j) === 39) {
          if (src.charCodeAt(j + 1) === 39) {
            name += "'";
            j += 2;
            continue;
          }
          break;
        }
        name += src[j];
        j++;
      }
      if (src.charCodeAt(j + 1) !== 33) throw new FormulaSyntaxError('Expected ! after sheet name', j + 1);
      const colon = name.indexOf(':');
      const sheet = colon >= 0 ? name.slice(0, colon) : name;
      const sheet2 = colon >= 0 ? name.slice(colon + 1) : undefined;
      i = readQualified(src, i, j + 2, sheet, sheet2, push);
      continue;
    }
    // numbers, or row ranges like 1:3
    if ((ch >= 48 && ch <= 57) || ch === 46 || ch === 36) {
      if (ch !== 46) {
        const body = readRefBody(src, i);
        if (body && body.spec.kind === 'rows') {
          const t = push('ref', i, body.end, src.slice(i, body.end));
          t.ref = { ...body.spec, sheet: null };
          i = body.end;
          continue;
        }
      }
      if (ch === 36) {
        const body = readRefBody(src, i);
        if (!body) throw new FormulaSyntaxError('Invalid reference', i);
        const t = push('ref', i, body.end, src.slice(i, body.end));
        t.ref = { ...body.spec, sheet: null };
        i = body.end;
        continue;
      }
      const m = matchAt(RE_NUM, src, i);
      if (!m) throw new FormulaSyntaxError('Invalid number', i);
      const t = push('num', i, i + m[0].length, m[0]);
      t.num = parseFloat(m[0]);
      i += m[0].length;
      continue;
    }
    // identifiers: sheet-qualified refs/names, refs, functions, names, booleans
    if (isIdentStart(ch)) {
      const sm = matchAt(RE_SHEET, src, i);
      if (sm) {
        i = readQualified(src, i, i + sm[0].length, sm[1], sm[2], push);
        continue;
      }
      const body = readRefBody(src, i);
      if (body) {
        const t = push('ref', i, body.end, src.slice(i, body.end));
        t.ref = { ...body.spec, sheet: null };
        i = body.end;
        continue;
      }
      const m = matchAt(RE_IDENT, src, i);
      if (!m) throw new FormulaSyntaxError('Unexpected character', i);
      const word = m[0];
      const end = i + word.length;
      if (src.charCodeAt(end) === 40) {
        push('func', i, end, word);
      } else {
        const up = word.toUpperCase();
        if (up === 'TRUE' || up === 'FALSE') push('bool', i, end, up);
        else push('name', i, end, word);
      }
      i = end;
      continue;
    }
    switch (ch) {
      case 40:
        push('lparen', i, i + 1, '(');
        i++;
        continue;
      case 41:
        push('rparen', i, i + 1, ')');
        i++;
        continue;
      case 44:
        push('comma', i, i + 1, ',');
        i++;
        continue;
      case 59:
        push('semi', i, i + 1, ';');
        i++;
        continue;
      case 123:
        push('lbrace', i, i + 1, '{');
        i++;
        continue;
      case 125:
        push('rbrace', i, i + 1, '}');
        i++;
        continue;
      case 60: {
        const next = src[i + 1];
        const op = next === '=' ? '<=' : next === '>' ? '<>' : '<';
        push('op', i, i + op.length, op);
        i += op.length;
        continue;
      }
      case 62: {
        const op = src[i + 1] === '=' ? '>=' : '>';
        push('op', i, i + op.length, op);
        i += op.length;
        continue;
      }
      case 43: case 45: case 42: case 47: case 94: case 38: case 61: case 37: case 58: case 64:
        push('op', i, i + 1, src[i]);
        i++;
        continue;
    }
    throw new FormulaSyntaxError('Unexpected character ' + src[i], i);
  }
  return out;
}

function isIdentStart(ch: number): boolean {
  return (ch >= 65 && ch <= 90) || (ch >= 97 && ch <= 122) || ch === 95 || ch === 92 || ch >= 0xc0;
}

/** After a sheet prefix: read a ref body or a sheet-scoped name. Returns the new position. */
function readQualified(
  src: string,
  start: number,
  pos: number,
  sheet: string,
  sheet2: string | undefined,
  push: (type: TokenType, start: number, end: number, text: string) => Token,
): number {
  if (src.startsWith('#REF!', pos)) {
    push('err', start, pos + 5, '#REF!');
    return pos + 5;
  }
  const body = readRefBody(src, pos);
  if (body) {
    const t = push('ref', start, body.end, src.slice(start, body.end));
    t.ref = { ...body.spec, sheet };
    if (sheet2 !== undefined) t.ref.sheet2 = sheet2;
    return body.end;
  }
  const m = matchAt(RE_IDENT, src, pos);
  if (!m) throw new FormulaSyntaxError('Invalid reference after sheet name', pos);
  // Sheet-scoped defined name; resolved by name only.
  push('name', start, pos + m[0].length, m[0]);
  return pos + m[0].length;
}
