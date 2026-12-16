/**
 * Excel number-format engine (pure, no DOM): value + format code -> display text and colour.
 * Shared by the TEXT/DOLLAR/FIXED functions and by src/xlsx for cell display.
 *
 *   formatValue(1234.5, '#,##0.00')            -> { text: '1,234.50', color: null }
 *   formatValue(-3, '0;[Red](0)')              -> { text: '(3)', color: '#FF0000' }
 *   formatValue(45292.75, 'yyyy-mm-dd hh:mm')  -> { text: '2024-01-01 18:00', ... }
 *
 * Supported: General, 0 # ? . , (thousands and trailing-comma scaling), %, E+/E-, fractions (# ?/?, ?/8),
 * up to four ;-sections with [conditions], [Red]/[ColorN], "literals", \x, _x (padding), *x (fill, reported),
 * @, dates (y m d, mmm/mmmm/mmmmm, ddd/dddd), times (h m s, .0 fractional seconds, AM/PM, A/P),
 * elapsed [h] [m] [s], [$€-407] currency/locale tags, [$-F800]/[$-F400] system date/time.
 * Compiled formats are cached, so formatting a visible cell is a few string operations.
 */
import { FormulaError, type Scalar } from './types';
import { serialToDate, weekday } from './dates';

export interface FormatResult {
  text: string;
  /** CSS colour from a [Red]/[ColorN] section, or null. */
  color: string | null;
  /** `*x` repeat-fill: the renderer may repeat `char` at string index `at` to fill the cell width. */
  fill?: { char: string; at: number };
}

export interface FormatOptions {
  /** Workbook uses the 1904 date system (serial 0 = 1904-01-01). */
  date1904?: boolean;
}

type DateKind = 'y' | 'M' | 'd' | 'h' | 'm' | 's' | 'H' | 'N' | 'S' | 'ampm' | 'ap' | 'fs';

type Tok =
  | { k: 'lit'; s: string }
  | { k: 'fill'; s: string }
  | { k: 'text' }
  | { k: 'general' }
  | { k: 'dig'; c: string }
  | { k: 'point' }
  | { k: 'comma' }
  | { k: 'pct' }
  | { k: 'exp'; s: string; plus: boolean }
  | { k: 'slash' }
  | { k: 'date'; t: DateKind; n: number; s: string };

interface Cond {
  op: string;
  v: number;
}

interface Section {
  toks: Tok[];
  color: string | null;
  cond: Cond | null;
  isDate: boolean;
  isText: boolean; // contains @ and no number placeholders
  hasDigits: boolean;
  // number layout
  pct: number;
  scale: number;
  thousands: boolean;
  intToks: Tok[];
  fracToks: Tok[];
  expToks: Tok[] | null;
  exp: { s: string; plus: boolean } | null;
  hasPoint: boolean;
  decimals: number;
  fraction: FractionLayout | null;
  // date layout
  hour12: boolean;
  fracSec: number;
}

interface FractionLayout {
  wholeToks: Tok[] | null;
  midToks: Tok[];
  numToks: Tok[];
  denToks: Tok[];
  fixedDen: number;
  denDigits: number;
  tailToks: Tok[];
}

interface Compiled {
  sections: Section[];
  textSection: Section | null;
}

const COLORS: Record<string, string> = {
  black: '#000000',
  blue: '#0000FF',
  cyan: '#00FFFF',
  green: '#00FF00',
  magenta: '#FF00FF',
  red: '#FF0000',
  white: '#FFFFFF',
  yellow: '#FFFF00',
};

/** Excel's default 56-colour palette, for [Color1]..[Color56]. */
const PALETTE = (
  '000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 ' +
  '9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF ' +
  '00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 ' +
  '003366 339966 003300 333300 993300 993366 333399 333333'
).split(' ');

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

const cache = new Map<string, Compiled>();
const CACHE_LIMIT = 2000;

/** Compile (cached) a format code. */
function compile(code: string): Compiled {
  let c = cache.get(code);
  if (c) return c;
  c = compileUncached(code);
  if (cache.size >= CACHE_LIMIT) cache.clear();
  cache.set(code, c);
  return c;
}

function splitSections(code: string): string[] {
  const out: string[] = [];
  let start = 0;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === '"') {
      const j = code.indexOf('"', i + 1);
      i = j < 0 ? code.length : j;
    } else if (ch === '\\' || ch === '_' || ch === '*') i++;
    else if (ch === '[') {
      const j = code.indexOf(']', i + 1);
      i = j < 0 ? code.length : j;
    } else if (ch === ';') {
      out.push(code.slice(start, i));
      start = i + 1;
    }
  }
  out.push(code.slice(start));
  return out;
}

/** Unquoted, unbracketed content of a section (for date detection). */
function bareText(s: string): string {
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (ch === '"') {
      const j = s.indexOf('"', i + 1);
      i = j < 0 ? s.length : j;
    } else if (ch === '\\' || ch === '_' || ch === '*') i++;
    else if (ch === '[') {
      const j = s.indexOf(']', i + 1);
      const inner = s.slice(i + 1, j < 0 ? s.length : j);
      if (/^(h+|m+|s+)$/i.test(inner)) out += 'h';
      i = j < 0 ? s.length : j;
    } else out += ch;
  }
  return out;
}

function isDateSection(s: string): boolean {
  const bare = bareText(s).replace(/general/gi, '').replace(/AM\/PM|A\/P/gi, 'h').replace(/E[+-]/gi, '');
  return /[ymdhse]/i.test(bare);
}

const SYSTEM_FORMATS: Record<string, string> = {
  F800: 'dddd, mmmm d, yyyy',
  F400: 'h:mm:ss AM/PM',
};

function compileUncached(code: string): Compiled {
  const raw = splitSections(code).slice(0, 4);
  const sections = raw.map((s) => compileSection(s));
  let textSection: Section | null = null;
  if (sections.length === 4) textSection = sections[3];
  else for (const s of sections) if (s.isText) textSection = s;
  const numSections = sections.length === 4 ? sections.slice(0, 3) : sections.filter((s) => !s.isText || sections.length === 1);
  return { sections: numSections.length ? numSections : [compileSection('General')], textSection };
}

function compileSection(src: string): Section {
  const sec: Section = {
    toks: [],
    color: null,
    cond: null,
    isDate: false,
    isText: false,
    hasDigits: false,
    pct: 0,
    scale: 0,
    thousands: false,
    intToks: [],
    fracToks: [],
    expToks: null,
    exp: null,
    hasPoint: false,
    decimals: 0,
    fraction: null,
    hour12: false,
    fracSec: 0,
  };
  // system long date/time formats
  const sys = /\[\$-(F800|F400)\]/i.exec(src);
  if (sys) src = SYSTEM_FORMATS[sys[1].toUpperCase()];
  const date = isDateSection(src);
  sec.isDate = date;
  const toks = sec.toks;
  const lit = (s: string): void => {
    const last = toks[toks.length - 1];
    if (last && last.k === 'lit') last.s += s;
    else toks.push({ k: 'lit', s });
  };
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    const lower = ch.toLowerCase();
    if (ch === '"') {
      const j = src.indexOf('"', i + 1);
      lit(src.slice(i + 1, j < 0 ? src.length : j));
      i = j < 0 ? src.length : j;
    } else if (ch === '\\') {
      if (i + 1 < src.length) lit(src[++i]);
    } else if (ch === '_') {
      i++;
      lit(' ');
    } else if (ch === '*') {
      if (i + 1 < src.length) toks.push({ k: 'fill', s: src[++i] });
    } else if (ch === '[') {
      const j = src.indexOf(']', i + 1);
      const inner = src.slice(i + 1, j < 0 ? src.length : j);
      i = j < 0 ? src.length : j;
      bracket(inner, sec, lit);
    } else if (ch === '@') {
      toks.push({ k: 'text' });
    } else if (src.substr(i, 7).toLowerCase() === 'general') {
      toks.push({ k: 'general' });
      i += 6;
    } else if (date) {
      if (src.substr(i, 5).toUpperCase() === 'AM/PM') {
        toks.push({ k: 'date', t: 'ampm', n: 0, s: src.substr(i, 5) });
        sec.hour12 = true;
        i += 4;
      } else if (src.substr(i, 3).toUpperCase() === 'A/P') {
        toks.push({ k: 'date', t: 'ap', n: 0, s: src.substr(i, 3) });
        sec.hour12 = true;
        i += 2;
      } else if (lower === 'y' || lower === 'm' || lower === 'd' || lower === 'h' || lower === 's' || lower === 'e') {
        let n = 1;
        while (i + n < src.length && src[i + n].toLowerCase() === lower) n++;
        i += n - 1;
        const t: DateKind = lower === 'e' ? 'y' : lower === 'm' ? 'M' : (lower as DateKind);
        toks.push({ k: 'date', t, n: lower === 'e' ? 4 : n, s: '' });
      } else if (ch === '.' && src[i + 1] === '0' && lastDate(toks)?.t.toLowerCase() === 's') {
        let n = 0;
        while (src[i + 1 + n] === '0') n++;
        toks.push({ k: 'date', t: 'fs', n, s: '' });
        sec.fracSec = Math.max(sec.fracSec, n);
        i += n;
      } else lit(ch);
    } else if (ch === '0' || ch === '#' || ch === '?') {
      toks.push({ k: 'dig', c: ch });
      sec.hasDigits = true;
    } else if (ch === '.') toks.push({ k: 'point' });
    else if (ch === ',') toks.push({ k: 'comma' });
    else if (ch === '%') toks.push({ k: 'pct' });
    else if ((ch === 'E' || ch === 'e') && (src[i + 1] === '+' || src[i + 1] === '-')) {
      toks.push({ k: 'exp', s: ch, plus: src[i + 1] === '+' });
      i++;
    } else if (ch === '/') toks.push({ k: 'slash' });
    else lit(ch);
  }
  if (date) resolveMinutes(sec);
  else layoutNumber(sec);
  sec.isText = !date && !sec.hasDigits && toks.some((t) => t.k === 'text');
  return sec;
}

function lastDate(toks: Tok[]): (Tok & { k: 'date' }) | null {
  for (let i = toks.length - 1; i >= 0; i--) {
    const t = toks[i];
    if (t.k === 'date') return t;
  }
  return null;
}

function bracket(inner: string, sec: Section, lit: (s: string) => void): void {
  const low = inner.toLowerCase();
  if (COLORS[low]) {
    sec.color = COLORS[low];
    return;
  }
  const cm = /^color\s*(\d+)$/.exec(low);
  if (cm) {
    const hex = PALETTE[+cm[1] - 1];
    if (hex) sec.color = '#' + hex;
    return;
  }
  const cond = /^(<=|>=|<>|<|>|=)\s*(-?\d*\.?\d+(?:e[+-]?\d+)?)$/.exec(low);
  if (cond) {
    sec.cond = { op: cond[1], v: parseFloat(cond[2]) };
    return;
  }
  if (/^(h+|m+|s+)$/.test(low)) {
    const t: DateKind = low[0] === 'h' ? 'H' : low[0] === 'm' ? 'N' : 'S';
    sec.toks.push({ k: 'date', t, n: low.length, s: '' });
    return;
  }
  if (inner.startsWith('$')) {
    const dash = inner.indexOf('-');
    const sym = inner.slice(1, dash < 0 ? inner.length : dash);
    if (sym) lit(sym);
  }
  // other tags (DBNum, locale ids) are ignored
}

/** 'm' means minutes after an hour token or before a seconds token. */
function resolveMinutes(sec: Section): void {
  const dates = sec.toks.filter((t): t is Tok & { k: 'date' } => t.k === 'date');
  for (let i = 0; i < dates.length; i++) {
    const t = dates[i];
    if (t.t !== 'M' || t.n > 2) continue;
    const prev = dates[i - 1];
    const next = dates[i + 1];
    if ((prev && (prev.t === 'h' || prev.t === 'H')) || (next && (next.t === 's' || next.t === 'S'))) t.t = 'm';
  }
}

function layoutNumber(sec: Section): void {
  const toks = sec.toks;
  // commas: thousands separator between digit placeholders, otherwise scaling (or a literal)
  const cleaned: Tok[] = [];
  let seenDigit = false;
  let seenPoint = false;
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i];
    if (t.k === 'comma') {
      let j = i + 1;
      while (j < toks.length && toks[j].k === 'comma') j++;
      const nextDig = j < toks.length && toks[j].k === 'dig';
      if (seenDigit && nextDig && !seenPoint) sec.thousands = true;
      else if (seenDigit) sec.scale++;
      else cleaned.push({ k: 'lit', s: ',' });
      continue;
    }
    if (t.k === 'dig') seenDigit = true;
    if (t.k === 'point') seenPoint = true;
    if (t.k === 'exp') seenDigit = false;
    if (t.k === 'pct') sec.pct++;
    cleaned.push(t);
  }
  const expIdx = cleaned.findIndex((t) => t.k === 'exp');
  const slashIdx = cleaned.findIndex((t) => t.k === 'slash');
  if (slashIdx >= 0 && expIdx < 0 && fractionLayout(sec, cleaned, slashIdx)) return;
  const head = expIdx >= 0 ? cleaned.slice(0, expIdx) : cleaned;
  if (expIdx >= 0) {
    const e = cleaned[expIdx] as Tok & { k: 'exp' };
    sec.exp = { s: e.s, plus: e.plus };
    sec.expToks = cleaned.slice(expIdx + 1).map((t) => (t.k === 'slash' ? { k: 'lit', s: '/' } : t));
  }
  const p = head.findIndex((t) => t.k === 'point');
  sec.hasPoint = p >= 0;
  sec.intToks = (p >= 0 ? head.slice(0, p) : head).map(slashLit);
  sec.fracToks = (p >= 0 ? head.slice(p + 1) : []).map((t) => (t.k === 'point' ? { k: 'lit', s: '.' } : slashLit(t)));
  sec.decimals = sec.fracToks.filter((t) => t.k === 'dig').length;
}

function slashLit(t: Tok): Tok {
  return t.k === 'slash' ? { k: 'lit', s: '/' } : t;
}

function fractionLayout(sec: Section, toks: Tok[], slash: number): boolean {
  // numerator: the run of digit placeholders immediately before '/'
  let ns = slash;
  while (ns > 0 && toks[ns - 1].k === 'dig') ns--;
  if (ns === slash) return false;
  let ds = slash + 1;
  let de = ds;
  let fixed = '';
  while (de < toks.length && toks[de].k === 'dig') de++;
  if (de === ds) {
    const t = toks[ds];
    const m = t && t.k === 'lit' ? /^(\d+)(.*)$/.exec(t.s) : null;
    if (!m) return false;
    fixed = m[1];
    de = ds + 1;
    if (m[2]) toks = [...toks.slice(0, de), { k: 'lit', s: m[2] }, ...toks.slice(de)];
  }
  const before = toks.slice(0, ns);
  let wEnd = before.length;
  while (wEnd > 0 && before[wEnd - 1].k !== 'dig') wEnd--;
  const hasWhole = wEnd > 0;
  sec.fraction = {
    wholeToks: hasWhole ? before.slice(0, wEnd) : null,
    midToks: hasWhole ? before.slice(wEnd) : before,
    numToks: toks.slice(ns, slash),
    denToks: fixed ? [] : toks.slice(ds, de),
    fixedDen: fixed ? parseInt(fixed, 10) : 0,
    denDigits: fixed ? fixed.length : de - ds,
    tailToks: toks.slice(de),
  };
  return true;
}

// ---- number rendering ----------------------------------------------------------------------------------------

/**
 * Decimal digits of v >= 0 rounded half-up to d decimals using Excel's 15 significant digits.
 * Returns [integer digits ('0' when zero), fraction digits (exactly d)].
 */
export function fixedParts(v: number, d: number): [string, string] {
  if (v === 0) return ['0', '0'.repeat(d)];
  if (d === 0 && Number.isInteger(v) && v < 1e15) return [String(v), ''];
  const [m, e] = v.toExponential(14).split('e');
  let digits = m.replace('.', '');
  let point = parseInt(e, 10) + 1; // digits before the decimal point
  const keep = point + d;
  if (keep < 0) return ['0', '0'.repeat(d)];
  if (keep < digits.length) {
    const up = digits.charCodeAt(keep) >= 53;
    digits = digits.slice(0, keep);
    if (up) {
      const arr = digits.split('');
      let i = arr.length - 1;
      while (i >= 0 && arr[i] === '9') arr[i--] = '0';
      if (i >= 0) arr[i] = String.fromCharCode(arr[i].charCodeAt(0) + 1);
      else {
        arr.unshift('1');
        point++;
      }
      digits = arr.join('');
    }
  }
  let int: string;
  let frac: string;
  if (point <= 0) {
    int = '0';
    frac = ('0'.repeat(-point) + digits).slice(0, d);
  } else {
    int = digits.slice(0, point).padEnd(point, '0');
    frac = digits.slice(point, point + d);
  }
  frac = frac.padEnd(d, '0');
  int = int.replace(/^0+(?=\d)/, '');
  return [int, frac];
}

/** Excel "General" display (fits ~11 characters: 0.333333333, 1.23457E+11). */
export function formatGeneral(n: number): string {
  if (!Number.isFinite(n)) return '#NUM!';
  if (n === 0) return '0';
  const a = Math.abs(n);
  const sign = n < 0 ? '-' : '';
  if (a >= 1e11 || a < 1e-4) return sign + scientific(a, 5, 2, true, 'E', true);
  const intLen = a >= 1 ? Math.floor(Math.log10(a)) + 1 : 1;
  const [i, f] = fixedParts(a, Math.max(0, 10 - intLen));
  const fr = f.replace(/0+$/, '');
  return sign + i + (fr ? '.' + fr : '');
}

function scientific(a: number, decimals: number, expDigits: number, trim: boolean, e: string, plus: boolean): string {
  let ex = a === 0 ? 0 : Math.floor(Math.log10(a));
  let [i, f] = fixedParts(a / Math.pow(10, ex), decimals);
  if (i.length > 1) {
    ex++;
    [i, f] = fixedParts(a / Math.pow(10, ex), decimals);
  }
  if (trim) f = f.replace(/0+$/, '');
  return i + (f ? '.' + f : '') + e + (ex < 0 ? '-' : plus ? '+' : '') + String(Math.abs(ex)).padStart(expDigits, '0');
}

/** Fill integer placeholders right-to-left (extra digits go to the leftmost placeholder). */
function fillInt(digits: string, toks: Tok[], thousands: boolean): string {
  const pieces: string[] = [];
  let di = digits.length - 1;
  let count = 0;
  let firstDig = -1;
  for (let i = 0; i < toks.length; i++)
    if (toks[i].k === 'dig') {
      firstDig = i;
      break;
    }
  const pushDigit = (ch: string): void => {
    if (thousands && count > 0 && count % 3 === 0) pieces.push(',');
    pieces.push(ch);
    count++;
  };
  for (let i = toks.length - 1; i >= 0; i--) {
    const t = toks[i];
    switch (t.k) {
      case 'dig':
        if (di >= 0) pushDigit(digits[di--]);
        else if (t.c === '0') pushDigit('0');
        else if (t.c === '?') pieces.push(' ');
        if (i === firstDig) while (di >= 0) pushDigit(digits[di--]);
        break;
      case 'lit':
        pieces.push(reverse(t.s));
        break;
      case 'pct':
        pieces.push('%');
        break;
      case 'fill':
        pieces.push(t.s + FILL_MARK); // reversed below
        break;
      default:
        break;
    }
  }
  if (firstDig < 0) while (di >= 0) pushDigit(digits[di--]);
  return reverse(pieces.join(''));
}

/** Marks a `*x` fill position inside rendered text (followed by the fill char); removed by extractFill. */
const FILL_MARK = '\u0001';

function extractFill(res: FormatResult): FormatResult {
  const at = res.text.indexOf(FILL_MARK);
  if (at < 0) return res;
  res.fill = { char: res.text[at + 1] ?? ' ', at };
  res.text = res.text.slice(0, at) + res.text.slice(at + 2).split(FILL_MARK).join('');
  return res;
}

function reverse(s: string): string {
  return s.length < 2 ? s : s.split('').reverse().join('');
}

function fillFrac(digits: string, toks: Tok[]): string {
  // trailing zeros of '#'/'?' placeholders are dropped / blanked
  const digToks: number[] = [];
  toks.forEach((t, i) => t.k === 'dig' && digToks.push(i));
  const shown: string[] = new Array(digToks.length);
  let trimming = true;
  for (let j = digToks.length - 1; j >= 0; j--) {
    const c = (toks[digToks[j]] as Tok & { k: 'dig' }).c;
    const d = digits[j];
    if (trimming && d === '0' && c !== '0') shown[j] = c === '?' ? ' ' : '';
    else {
      trimming = false;
      shown[j] = d;
    }
  }
  let s = '';
  let j = 0;
  for (const t of toks) {
    if (t.k === 'dig') s += shown[j++];
    else if (t.k === 'lit') s += t.s;
    else if (t.k === 'pct') s += '%';
    else if (t.k === 'fill') s += FILL_MARK + t.s;
  }
  return s;
}

function renderNumber(n: number, sec: Section, neg: boolean): string {
  if (!sec.hasDigits) {
    let s = '';
    for (const t of sec.toks) {
      if (t.k === 'lit') s += t.s;
      else if (t.k === 'general') s += formatGeneral(n);
      else if (t.k === 'pct') s += '%';
      else if (t.k === 'fill') s += FILL_MARK + t.s;
    }
    if (sec.toks.some((t) => t.k === 'general') && neg) s = '-' + s;
    return s;
  }
  const v = n * Math.pow(100, sec.pct) / Math.pow(1000, sec.scale);
  let s: string;
  if (sec.fraction) s = renderFraction(v, sec.fraction);
  else if (sec.exp) s = renderExp(v, sec);
  else {
    const [i, f] = fixedParts(v, sec.decimals);
    const zeroInt = i === '0';
    s = fillInt(zeroInt ? '' : i, sec.intToks, sec.thousands);
    if (sec.hasPoint) s += '.' + fillFrac(f, sec.fracToks);
  }
  return neg ? '-' + s : s;
}

function renderExp(v: number, sec: Section): string {
  const intPh = sec.intToks.filter((t) => t.k === 'dig') as (Tok & { k: 'dig' })[];
  const I = Math.max(1, intPh.length);
  const eng = intPh.length > 1 && intPh.some((t) => t.c === '#');
  const expPh = (sec.expToks ?? []).filter((t) => t.k === 'dig').length;
  let ex = 0;
  let i = '0';
  let f = '0'.repeat(sec.decimals);
  if (v !== 0) {
    const mag = Math.floor(Math.log10(v));
    ex = eng ? Math.floor(mag / I) * I : mag - (I - 1);
    [i, f] = fixedParts(v / Math.pow(10, ex), sec.decimals);
    const limit = eng ? I : I;
    if (i.length > limit) {
      ex += eng ? I : 1;
      [i, f] = fixedParts(v / Math.pow(10, ex), sec.decimals);
    }
  }
  let s = fillInt(i === '0' ? '' : i, sec.intToks, false);
  if (s === '' || /^\s*$/.test(s)) s = s + (intPh.some((t) => t.c === '0') ? '' : '0');
  if (sec.hasPoint) s += '.' + fillFrac(f, sec.fracToks);
  const exp = sec.exp as { s: string; plus: boolean };
  s += exp.s + (ex < 0 ? '-' : exp.plus ? '+' : '') + String(Math.abs(ex)).padStart(expPh, '0');
  for (const t of sec.expToks ?? []) if (t.k === 'lit') s += t.s;
  return s;
}

/** Best rational approximation of x with denominator <= maxDen (continued fractions). */
export function approxFraction(x: number, maxDen: number): [number, number] {
  if (Number.isInteger(x)) return [x, 1];
  let h0 = 0, h1 = 1, k0 = 1, k1 = 0;
  let y = x;
  for (let iter = 0; iter < 64; iter++) {
    const a = Math.floor(y);
    const h2 = a * h1 + h0;
    const k2 = a * k1 + k0;
    if (k2 > maxDen) {
      const t = Math.floor((maxDen - k0) / k1);
      const hs = h0 + t * h1;
      const ks = k0 + t * k1;
      if (ks > 0 && Math.abs(x - hs / ks) < Math.abs(x - h1 / k1)) return [hs, ks];
      return [h1, k1];
    }
    h0 = h1; h1 = h2; k0 = k1; k1 = k2;
    const rem = y - a;
    if (rem < 1e-12) break;
    y = 1 / rem;
  }
  return [h1, k1];
}

function padPh(s: string, toks: Tok[], left: boolean): string {
  const ph = toks.filter((t) => t.k === 'dig') as (Tok & { k: 'dig' })[];
  if (s.length >= ph.length) return s;
  let out = s;
  for (let j = ph.length - s.length - 1; j >= 0; j--) {
    const c = left ? ph[j].c : ph[ph.length - 1 - j].c;
    const pad = c === '0' ? '0' : c === '?' ? ' ' : '';
    out = left ? pad + out : out + pad;
  }
  return out;
}

function litText(toks: Tok[]): string {
  let s = '';
  for (const t of toks) if (t.k === 'lit') s += t.s;
  return s;
}

function renderFraction(v: number, fl: FractionLayout): string {
  let whole = fl.wholeToks ? Math.floor(v) : 0;
  const rest = v - whole;
  let num: number;
  let den: number;
  if (fl.fixedDen > 0) {
    den = fl.fixedDen;
    num = Math.round(rest * den);
  } else {
    [num, den] = approxFraction(rest, Math.pow(10, fl.denDigits) - 1);
  }
  if (fl.wholeToks && num === den) {
    whole++;
    num = 0;
  }
  let s = '';
  if (fl.wholeToks) {
    const showZero = whole === 0 && num === 0;
    s += fillInt(whole === 0 && !showZero ? '' : String(whole), fl.wholeToks, false);
  }
  const numS = padPh(String(num), fl.numToks, true);
  const denS = fl.fixedDen > 0 ? String(den) : padPh(String(den), fl.denToks, false);
  const fracPart = litText(fl.midToks) + numS + '/' + denS;
  if (fl.wholeToks && num === 0) s += ' '.repeat(fracPart.length);
  else s += fracPart;
  return s + litText(fl.tailToks);
}

// ---- dates ---------------------------------------------------------------------------------------------------

function pad2(n: number): string {
  return n < 10 ? '0' + n : String(n);
}

function renderDate(serial: number, sec: Section, opts: FormatOptions | undefined): string {
  if (serial < 0 || serial >= 2958466) return '#'.repeat(11);
  const unit = 1000 / Math.pow(10, Math.min(3, sec.fracSec)); // rounding unit in ms
  const totalMs = Math.round((serial * 86400000) / unit) * unit;
  let day = Math.floor(totalMs / 86400000);
  const msInDay = totalMs - day * 86400000;
  if (opts?.date1904) day += 1462;
  const needDate = sec.toks.some((t) => t.k === 'date' && (t.t === 'y' || t.t === 'M' || t.t === 'd'));
  const dp = needDate ? serialToDate(day) : { year: 1900, month: 1, day: 0 };
  const hour = Math.floor(msInDay / 3600000);
  const minute = Math.floor((msInDay % 3600000) / 60000);
  const second = Math.floor((msInDay % 60000) / 1000);
  const ms = msInDay % 1000;
  let s = '';
  for (const t of sec.toks) {
    switch (t.k) {
      case 'lit':
        s += t.s;
        break;
      case 'general':
        s += formatGeneral(serial);
        break;
      case 'date':
        switch (t.t) {
          case 'y':
            s += t.n <= 2 ? pad2(dp.year % 100) : String(dp.year);
            break;
          case 'M':
            s +=
              t.n === 1 ? String(dp.month) : t.n === 2 ? pad2(dp.month) : t.n === 3 ? MONTHS[dp.month - 1].slice(0, 3) : t.n === 5 ? MONTHS[dp.month - 1][0] : MONTHS[dp.month - 1];
            break;
          case 'd': {
            if (t.n <= 2) s += t.n === 1 ? String(dp.day) : pad2(dp.day);
            else {
              const name = DAYS[weekday(day) - 1];
              s += t.n === 3 ? name.slice(0, 3) : name;
            }
            break;
          }
          case 'h': {
            const h = sec.hour12 ? hour % 12 || 12 : hour;
            s += t.n >= 2 ? pad2(h) : String(h);
            break;
          }
          case 'm':
            s += t.n >= 2 ? pad2(minute) : String(minute);
            break;
          case 's':
            s += t.n >= 2 ? pad2(second) : String(second);
            break;
          case 'H':
          case 'N':
          case 'S': {
            const div = t.t === 'H' ? 3600000 : t.t === 'N' ? 60000 : 1000;
            s += String(Math.floor(totalMs / div)).padStart(t.n, '0');
            break;
          }
          case 'fs':
            s += '.' + String(ms).padStart(3, '0').slice(0, t.n);
            break;
          case 'ampm': {
            const pm = hour >= 12;
            const lowerCase = t.s[0] === 'a' || t.s[0] === 'p';
            const v = pm ? 'PM' : 'AM';
            s += lowerCase ? v.toLowerCase() : v;
            break;
          }
          case 'ap': {
            const v = hour >= 12 ? 'P' : 'A';
            s += t.s[0] === 'a' ? v.toLowerCase() : v;
            break;
          }
        }
        break;
      default:
        break;
    }
  }
  return s;
}

// ---- public API ----------------------------------------------------------------------------------------------

function condMatch(c: Cond, n: number): boolean {
  switch (c.op) {
    case '<':
      return n < c.v;
    case '<=':
      return n <= c.v;
    case '>':
      return n > c.v;
    case '>=':
      return n >= c.v;
    case '=':
      return n === c.v;
    default:
      return n !== c.v;
  }
}

/** Pick the section for a number; returns the section and whether a '-' must be shown. */
function pickSection(c: Compiled, n: number): { sec: Section; neg: boolean; value: number } {
  const secs = c.sections;
  const hasCond = secs.some((s) => s.cond !== null);
  if (hasCond) {
    for (let i = 0; i < secs.length; i++) {
      const s = secs[i];
      if (s.cond ? condMatch(s.cond, n) : i === secs.length - 1 || i === 2) {
        // a second section with a negative-only condition shows the magnitude
        const absolute = i === 1 && n < 0 && (!s.cond || s.cond.v <= 0);
        return { sec: s, neg: n < 0 && !absolute && !s.isDate, value: absolute ? -n : n };
      }
    }
    const last = secs[secs.length - 1];
    return { sec: last, neg: n < 0, value: n };
  }
  if (secs.length === 1 || n > 0 || (n === 0 && secs.length === 2)) {
    return { sec: secs[0], neg: n < 0 && !secs[0].isDate, value: n };
  }
  if (n < 0) return { sec: secs[1], neg: false, value: -n };
  return { sec: secs[2] ?? secs[0], neg: false, value: n };
}

/** Format a number with a format code (sections, colours, dates...). */
export function formatNumber(n: number, code: string, opts?: FormatOptions): FormatResult {
  if (!Number.isFinite(n)) return { text: '#NUM!', color: null };
  if (code === '' || code === 'General' || code === 'general') return { text: formatGeneral(n), color: null };
  const c = compile(code);
  const { sec, neg, value } = pickSection(c, n);
  const res: FormatResult = { text: '', color: sec.color };
  if (sec.isDate) {
    // Excel's 1900 date system cannot show negative dates or times, elapsed ([h] [m] [s]) included: ####.
    // The 1904 system shows negative elapsed durations with a sign.
    const elapsed = sec.toks.some((t) => t.k === 'date' && (t.t === 'H' || t.t === 'N' || t.t === 'S'));
    if (value < 0) res.text = elapsed && opts?.date1904 ? '-' + renderDate(-value, sec, opts) : '#'.repeat(11);
    else res.text = (neg ? '-' : '') + renderDate(value, sec, opts);
  }
  else if (sec.isText) res.text = sec.toks.map((t) => (t.k === 'lit' ? t.s : t.k === 'text' ? formatGeneral(n) : '')).join('');
  else res.text = renderNumber(Math.abs(value), sec, neg);
  return extractFill(res);
}

/** Format text with a format code (uses the text section / '@'; otherwise the text is shown unchanged). */
export function formatText(text: string, code: string): FormatResult {
  if (code === '' || code === 'General' || code === '@') return { text, color: null };
  const c = compile(code);
  const sec = c.textSection;
  if (!sec) return { text, color: null };
  let s = '';
  const res: FormatResult = { text: '', color: sec.color };
  for (const t of sec.toks) {
    if (t.k === 'lit') s += t.s;
    else if (t.k === 'text') s += text;
    else if (t.k === 'fill') res.fill = { char: t.s, at: s.length };
  }
  res.text = s;
  return res;
}

/** Format any cell value. Booleans show TRUE/FALSE, errors their code, blanks ''. */
export function formatValue(value: Scalar, code: string, opts?: FormatOptions): FormatResult {
  if (typeof value === 'number') return formatNumber(value, code, opts);
  if (typeof value === 'string') return formatText(value, code);
  if (value === null) return { text: '', color: null };
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', color: null };
  return { text: (value as FormulaError).code, color: null };
}

/** True when the format's first section renders dates/times. */
export function isDateTimeFormat(code: string): boolean {
  if (!code || code === 'General') return false;
  return compile(code).sections[0].isDate;
}
