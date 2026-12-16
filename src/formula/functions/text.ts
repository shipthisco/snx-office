/**
 * Text functions: CONCAT, TEXTJOIN, LEFT/RIGHT/MID, LEN, UPPER/LOWER/PROPER, TRIM, CLEAN, SUBSTITUTE, REPLACE,
 * FIND, SEARCH (wildcards), TEXT (Excel format codes via ../numfmt), VALUE, NUMBERVALUE, REPT, EXACT, CHAR, CODE,
 * UNICHAR, UNICODE, DOLLAR, FIXED, T, TEXTBEFORE, TEXTAFTER.
 * Also exports the wildcard matcher shared with the lookup functions.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, parseNumericText, toBoolean, toNumber, toText, type Value } from '../values';
import { formatNumber, formatText } from '../numfmt';
import { isDate1904Active } from '../dates';
import { registerFunctions, type FnContext } from './registry';

const MAX_TEXT = 32767;

// ---- wildcards (shared with lookup.ts) ----------------------------------------------------------------------

/** True when text contains Excel wildcard syntax (* ? or ~ escapes). */
export function hasWildcard(s: string): boolean {
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 42 || c === 63 || c === 126) return true;
  }
  return false;
}

const reCache = new Map<string, RegExp>();

/** Case-insensitive RegExp for an Excel wildcard pattern; anchored = whole-string match. Cached. */
export function wildcardRegExp(pattern: string, anchored: boolean): RegExp {
  const key = (anchored ? '^' : '~') + pattern;
  let re = reCache.get(key);
  if (re) return re;
  let src = '';
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i];
    if (ch === '~' && i + 1 < pattern.length && '*?~'.includes(pattern[i + 1])) src += '\\' + pattern[++i];
    else if (ch === '*') src += '[\\s\\S]*';
    else if (ch === '?') src += '[\\s\\S]';
    else src += ch.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
  }
  re = new RegExp(anchored ? '^' + src + '$' : src, 'i');
  if (reCache.size > 500) reCache.clear();
  reCache.set(key, re);
  return re;
}

// ---- helpers ------------------------------------------------------------------------------------------------

function text(v: Value): string | FormulaError {
  return toText(v as Scalar);
}

function int(v: Value): number | FormulaError {
  const n = toNumber(v as Scalar);
  return n instanceof FormulaError ? n : Math.trunc(n);
}

function limit(s: string): string | FormulaError {
  return s.length > MAX_TEXT ? ERR.VALUE : s;
}

/** Round half away from zero to d decimals (d may be negative). */
function roundTo(n: number, d: number): number {
  const p = Math.pow(10, d);
  const v = Math.round(Math.abs(n) * p * (1 + 1e-15)) / p;
  return n < 0 ? -v : v;
}

// Windows-1252 code points 128..159 (what CHAR/CODE use on Windows Excel).
const CP1252 = [
  0x20ac, 0x81, 0x201a, 0x192, 0x201e, 0x2026, 0x2020, 0x2021, 0x2c6, 0x2030, 0x160, 0x2039, 0x152, 0x8d, 0x17d, 0x8f,
  0x90, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022, 0x2013, 0x2014, 0x2dc, 0x2122, 0x161, 0x203a, 0x153, 0x9d, 0x17e, 0x178,
];

function isLetter(ch: string): boolean {
  return ch.toLowerCase() !== ch.toUpperCase();
}

function textJoin(delims: string[], ignoreEmpty: boolean, args: Value[], ctx: FnContext): Value {
  let out = '';
  let n = 0;
  let error: FormulaError | null = null;
  const add = (x: Scalar): boolean => {
    if (x instanceof FormulaError) {
      error = x;
      return false;
    }
    const t = toText(x) as string;
    if (ignoreEmpty && t === '') return true;
    if (n > 0 && delims.length) out += delims[(n - 1) % delims.length];
    out += t;
    n++;
    if (out.length > MAX_TEXT) {
      error = ERR.VALUE;
      return false;
    }
    return true;
  };
  for (const a of args) {
    if (a instanceof Ref || Array.isArray(a)) ctx.forEach(a, add);
    else add(a);
    if (error) return error;
  }
  return out;
}

function findIn(needle: string, hay: string, startArg: Value | undefined, wildcard: boolean): Value {
  let start = 1;
  if (startArg !== undefined && startArg !== null) {
    const s = int(startArg);
    if (s instanceof FormulaError) return s;
    start = s;
  }
  if (start < 1 || start > hay.length + 1) return ERR.VALUE;
  if (needle === '') return start;
  if (!wildcard) {
    const i = hay.indexOf(needle, start - 1);
    return i < 0 ? ERR.VALUE : i + 1;
  }
  if (!hasWildcard(needle)) {
    const i = hay.toLowerCase().indexOf(needle.toLowerCase(), start - 1);
    return i < 0 ? ERR.VALUE : i + 1;
  }
  const m = wildcardRegExp(needle, false).exec(hay.slice(start - 1));
  return m ? m.index + start : ERR.VALUE;
}

function beforeAfter(args: Value[], ctx: FnContext, after: boolean): Value {
  const t = text(args[0]);
  if (t instanceof FormulaError) return t;
  const d = text(args[1]);
  if (d instanceof FormulaError) return d;
  let instance = 1;
  if (args.length > 2 && !ctx.isMissing(2)) {
    const i = int(args[2]);
    if (i instanceof FormulaError) return i;
    instance = i;
  }
  const ci = args.length > 3 && !ctx.isMissing(3) ? toNumber(args[3] as Scalar) === 1 : false;
  let matchEnd = false;
  if (args.length > 4 && !ctx.isMissing(4)) {
    const b = toBoolean(args[4] as Scalar);
    if (b instanceof FormulaError) return b;
    matchEnd = b;
  }
  const notFound = (): Value => (args.length > 5 && !ctx.isMissing(5) ? (args[5] as Scalar) : ERR.NA);
  if (instance === 0 || Math.abs(instance) > t.length + 1) return ERR.VALUE;
  if (d === '') return after ? (instance > 0 ? t : '') : instance > 0 ? '' : t;
  const hay = ci ? t.toLowerCase() : t;
  const needle = ci ? d.toLowerCase() : d;
  let pos = -1;
  if (instance > 0) {
    let from = 0;
    for (let k = 0; k < instance; k++) {
      pos = hay.indexOf(needle, from);
      if (pos < 0) break;
      from = pos + needle.length;
    }
    if (pos < 0 && matchEnd && countOf(hay, needle) === instance - 1) pos = t.length;
  } else {
    let from = hay.length;
    for (let k = 0; k < -instance; k++) {
      pos = from < 0 ? -1 : hay.lastIndexOf(needle, from);
      if (pos < 0) break;
      from = pos - 1;
    }
    if (pos < 0 && matchEnd && countOf(hay, needle) === -instance - 1) return after ? t : '';
  }
  if (pos < 0) return notFound();
  if (pos === t.length) return after ? '' : t;
  return after ? t.slice(pos + d.length) : t.slice(0, pos);
}

function countOf(hay: string, needle: string): number {
  let n = 0;
  for (let i = hay.indexOf(needle); i >= 0; i = hay.indexOf(needle, i + needle.length)) n++;
  return n;
}

registerFunctions({
  CONCAT: { minArgs: 1, maxArgs: 255, arrayArgs: true, fn: (args, ctx) => textJoin([], false, args, ctx) },
  TEXTJOIN: {
    minArgs: 3,
    maxArgs: 255,
    arrayArgs: true,
    fn: (args, ctx) => {
      const delims: string[] = [];
      let err: FormulaError | null = null;
      ctx.forEach(args[0], (x) => {
        const t = toText(x);
        if (t instanceof FormulaError) {
          err = t;
          return false;
        }
        delims.push(t);
        return true;
      });
      if (err) return err;
      const ig = toBoolean(ctx.scalar(args[1]));
      if (ig instanceof FormulaError) return ig;
      return textJoin(delims, ig, args.slice(2), ctx);
    },
  },
  LEFT: {
    minArgs: 1,
    maxArgs: 2,
    lift: true,
    fn: (args) => {
      const t = text(args[0]);
      if (t instanceof FormulaError) return t;
      const n = args.length > 1 ? int(args[1]) : 1;
      if (n instanceof FormulaError) return n;
      return n < 0 ? ERR.VALUE : t.slice(0, n);
    },
  },
  RIGHT: {
    minArgs: 1,
    maxArgs: 2,
    lift: true,
    fn: (args) => {
      const t = text(args[0]);
      if (t instanceof FormulaError) return t;
      const n = args.length > 1 ? int(args[1]) : 1;
      if (n instanceof FormulaError) return n;
      if (n < 0) return ERR.VALUE;
      return n === 0 ? '' : t.slice(-n);
    },
  },
  MID: {
    minArgs: 3,
    lift: true,
    fn: ([a, s, l]) => {
      const t = text(a);
      if (t instanceof FormulaError) return t;
      const start = int(s);
      if (start instanceof FormulaError) return start;
      const n = int(l);
      if (n instanceof FormulaError) return n;
      if (start < 1 || n < 0) return ERR.VALUE;
      return t.substr(start - 1, n);
    },
  },
  LEN: {
    minArgs: 1,
    lift: true,
    fn: ([a]) => {
      const t = text(a);
      return t instanceof FormulaError ? t : t.length;
    },
  },
  UPPER: { minArgs: 1, lift: true, fn: ([a]) => mapText(a, (t) => t.toUpperCase()) },
  LOWER: { minArgs: 1, lift: true, fn: ([a]) => mapText(a, (t) => t.toLowerCase()) },
  PROPER: {
    minArgs: 1,
    lift: true,
    fn: ([a]) =>
      mapText(a, (t) => {
        let out = '';
        let prevLetter = false;
        for (const ch of t) {
          const letter = isLetter(ch);
          out += letter ? (prevLetter ? ch.toLowerCase() : ch.toUpperCase()) : ch;
          prevLetter = letter;
        }
        return out;
      }),
  },
  TRIM: { minArgs: 1, lift: true, fn: ([a]) => mapText(a, (t) => t.replace(/ +/g, ' ').replace(/^ | $/g, '')) },
  CLEAN: { minArgs: 1, lift: true, fn: ([a]) => mapText(a, (t) => t.replace(/[\x00-\x1f]/g, '')) },
  SUBSTITUTE: {
    minArgs: 3,
    maxArgs: 4,
    lift: true,
    fn: (args) => {
      const t = text(args[0]);
      if (t instanceof FormulaError) return t;
      const from = text(args[1]);
      if (from instanceof FormulaError) return from;
      const to = text(args[2]);
      if (to instanceof FormulaError) return to;
      if (from === '') return t;
      if (args.length < 4) return limit(t.split(from).join(to));
      const inst = int(args[3]);
      if (inst instanceof FormulaError) return inst;
      if (inst < 1) return ERR.VALUE;
      let pos = -1;
      for (let k = 0, from0 = 0; k < inst; k++) {
        pos = t.indexOf(from, from0);
        if (pos < 0) return t;
        from0 = pos + from.length;
      }
      return limit(t.slice(0, pos) + to + t.slice(pos + from.length));
    },
  },
  REPLACE: {
    minArgs: 4,
    lift: true,
    fn: ([a, s, l, r]) => {
      const t = text(a);
      if (t instanceof FormulaError) return t;
      const start = int(s);
      if (start instanceof FormulaError) return start;
      const n = int(l);
      if (n instanceof FormulaError) return n;
      const rep = text(r);
      if (rep instanceof FormulaError) return rep;
      if (start < 1 || n < 0) return ERR.VALUE;
      return limit(t.slice(0, start - 1) + rep + t.slice(start - 1 + n));
    },
  },
  FIND: {
    minArgs: 2,
    maxArgs: 3,
    lift: true,
    fn: (args) => {
      const n = text(args[0]);
      if (n instanceof FormulaError) return n;
      const h = text(args[1]);
      if (h instanceof FormulaError) return h;
      return findIn(n, h, args[2], false);
    },
  },
  SEARCH: {
    minArgs: 2,
    maxArgs: 3,
    lift: true,
    fn: (args) => {
      const n = text(args[0]);
      if (n instanceof FormulaError) return n;
      const h = text(args[1]);
      if (h instanceof FormulaError) return h;
      return findIn(n, h, args[2], true);
    },
  },
  TEXT: {
    minArgs: 2,
    lift: true,
    fn: ([v, f]) => {
      const fmt = text(f);
      if (fmt instanceof FormulaError) return fmt;
      const x = v as Scalar;
      if (x instanceof FormulaError) return x;
      if (typeof x === 'boolean') return x ? 'TRUE' : 'FALSE';
      let n: number | null = typeof x === 'number' ? x : x === null ? 0 : parseNumericText(x);
      if (n === null) return formatText(x as string, fmt).text;
      n = Number.isFinite(n) ? n : 0;
      return formatNumber(n, fmt, { date1904: isDate1904Active() }).text;
    },
  },
  VALUE: {
    minArgs: 1,
    lift: true,
    fn: ([v]) => {
      const x = v as Scalar;
      if (typeof x === 'number' || x instanceof FormulaError) return x;
      if (x === null) return 0;
      if (typeof x === 'boolean') return ERR.VALUE;
      const n = parseNumericText(x);
      return n === null ? ERR.VALUE : n;
    },
  },
  NUMBERVALUE: {
    minArgs: 1,
    maxArgs: 3,
    lift: true,
    fn: (args) => {
      const t = text(args[0]);
      if (t instanceof FormulaError) return t;
      const dec = args.length > 1 && args[1] !== null ? text(args[1]) : '.';
      if (dec instanceof FormulaError) return dec;
      const grp = args.length > 2 && args[2] !== null ? text(args[2]) : ',';
      if (grp instanceof FormulaError) return grp;
      const d = dec[0] ?? '.';
      const g = grp[0] ?? '';
      if (g !== '' && d === g) return ERR.VALUE;
      let s = t.replace(/\s+/g, '');
      if (s === '') return 0;
      let pct = 0;
      while (s.endsWith('%')) {
        pct++;
        s = s.slice(0, -1);
      }
      const di = s.indexOf(d);
      if (di >= 0 && g !== '' && s.indexOf(g, di) >= 0) return ERR.VALUE;
      if (g !== '') s = s.split(g).join('');
      if (d !== '.') s = s.replace(d, '.');
      if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(s)) return ERR.VALUE;
      return parseFloat(s) / Math.pow(100, pct);
    },
  },
  REPT: {
    minArgs: 2,
    lift: true,
    fn: ([a, b]) => {
      const t = text(a);
      if (t instanceof FormulaError) return t;
      const n = int(b);
      if (n instanceof FormulaError) return n;
      if (n < 0 || t.length * n > MAX_TEXT) return ERR.VALUE;
      return t.repeat(n);
    },
  },
  EXACT: {
    minArgs: 2,
    lift: true,
    fn: ([a, b]) => {
      const x = text(a);
      if (x instanceof FormulaError) return x;
      const y = text(b);
      if (y instanceof FormulaError) return y;
      return x === y;
    },
  },
  CHAR: {
    minArgs: 1,
    lift: true,
    fn: ([a]) => {
      const n = int(a);
      if (n instanceof FormulaError) return n;
      if (n < 1 || n > 255) return ERR.VALUE;
      return String.fromCharCode(n >= 128 && n < 160 ? CP1252[n - 128] : n);
    },
  },
  CODE: {
    minArgs: 1,
    lift: true,
    fn: ([a]) => {
      const t = text(a);
      if (t instanceof FormulaError) return t;
      if (t === '') return ERR.VALUE;
      const c = t.charCodeAt(0);
      if (c < 128 || (c >= 160 && c < 256)) return c;
      const i = CP1252.indexOf(c);
      return i >= 0 ? 128 + i : 63; // '?' like Excel for unmappable characters
    },
  },
  UNICHAR: {
    minArgs: 1,
    lift: true,
    fn: ([a]) => {
      const n = int(a);
      if (n instanceof FormulaError) return n;
      if (n < 1 || n > 0x10ffff || (n >= 0xd800 && n <= 0xdfff)) return ERR.VALUE;
      return String.fromCodePoint(n);
    },
  },
  UNICODE: {
    minArgs: 1,
    lift: true,
    fn: ([a]) => {
      const t = text(a);
      if (t instanceof FormulaError) return t;
      return t === '' ? ERR.VALUE : (t.codePointAt(0) as number);
    },
  },
  DOLLAR: {
    minArgs: 1,
    maxArgs: 2,
    lift: true,
    fn: (args) => {
      const n = toNumber(args[0] as Scalar);
      if (n instanceof FormulaError) return n;
      const d = args.length > 1 && args[1] !== null ? int(args[1]) : 2;
      if (d instanceof FormulaError) return d;
      if (d > 127) return ERR.VALUE;
      const dec = Math.max(0, d);
      const body = '"$"#,##0' + (dec > 0 ? '.' + '0'.repeat(dec) : '');
      return formatNumber(roundTo(n, d), body + ';(' + body + ')').text;
    },
  },
  FIXED: {
    minArgs: 1,
    maxArgs: 3,
    lift: true,
    fn: (args) => {
      const n = toNumber(args[0] as Scalar);
      if (n instanceof FormulaError) return n;
      const d = args.length > 1 && args[1] !== null ? int(args[1]) : 2;
      if (d instanceof FormulaError) return d;
      if (d > 127) return ERR.VALUE;
      const nc = args.length > 2 ? toBoolean(args[2] as Scalar) : false;
      if (nc instanceof FormulaError) return nc;
      const dec = Math.max(0, d);
      return formatNumber(roundTo(n, d), (nc ? '0' : '#,##0') + (dec > 0 ? '.' + '0'.repeat(dec) : '')).text;
    },
  },
  T: {
    minArgs: 1,
    lift: true,
    fn: ([a]) => {
      const x = a as Scalar;
      if (x instanceof FormulaError) return x;
      return typeof x === 'string' ? x : '';
    },
  },
  TEXTBEFORE: { minArgs: 2, maxArgs: 6, lift: [0, 1, 2, 3, 4, 5], fn: (args, ctx) => beforeAfter(args, ctx, false) },
  TEXTAFTER: { minArgs: 2, maxArgs: 6, lift: [0, 1, 2, 3, 4, 5], fn: (args, ctx) => beforeAfter(args, ctx, true) },
});

function mapText(a: Value, f: (t: string) => string): Scalar {
  const t = text(a);
  return t instanceof FormulaError ? t : f(t);
}
