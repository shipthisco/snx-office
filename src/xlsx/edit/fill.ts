/**
 * AutoFill series detection (pure): given the source values of one lane (a column when filling down,
 * a row when filling right), produce the values for the filled cells. Numbers follow a linear trend,
 * dates step by day/month/year, "Item 1" counts up, weekday and month names cycle; anything else
 * repeats the source pattern.
 */
import type { Scalar } from '../../formula/types';
import { dateToSerial, serialToDate, daysInMonth, fromSystemSerial, toSystemSerial } from '../../formula/dates';

const DAYS_SHORT = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const DAYS_LONG = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
const MONTHS_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const LISTS = [DAYS_SHORT, DAYS_LONG, MONTHS_SHORT, MONTHS_LONG];

function matchCase(sample: string, word: string): string {
  if (sample === sample.toUpperCase()) return word.toUpperCase();
  if (sample === sample.toLowerCase()) return word.toLowerCase();
  return word;
}

/**
 * Values for `count` cells after the source (or before it when `backward`), or null when the source
 * should simply be repeated (copy). `isDate` marks numeric source cells formatted as dates.
 */
export function extendSeries(src: Scalar[], isDate: boolean, count: number, backward = false): Scalar[] | null {
  if (!src.length) return null;
  const out: Scalar[] = [];
  const pos = (k: number): number => (backward ? -(k + 1) : src.length + k);

  // Numbers (and dates).
  if (src.every((v) => typeof v === 'number')) {
    const nums = src as number[];
    if (isDate) {
      const step = dateStep(nums);
      if (step) {
        for (let k = 0; k < count; k++) out.push(addDate(nums[0]!, step, pos(k)));
        return out;
      }
    }
    if (nums.length === 1) {
      if (!isDate) return null; // Excel copies a single number (Ctrl toggles to a series).
      for (let k = 0; k < count; k++) out.push(nums[0]! + pos(k));
      return out;
    }
    const { a, b } = linearFit(nums);
    for (let k = 0; k < count; k++) out.push(clean(a + b * pos(k)));
    return out;
  }

  // Weekday / month names.
  if (src.every((v) => typeof v === 'string')) {
    const strs = src as string[];
    for (const list of LISTS) {
      const idx = strs.map((s) => list.findIndex((w) => w.toLowerCase() === s.trim().toLowerCase()));
      if (idx.some((i) => i < 0)) continue;
      const step = idx.length > 1 ? idx[1]! - idx[0]! : 1;
      if (idx.length > 2 && idx.some((v, i) => i > 0 && mod(v - idx[i - 1]!, list.length) !== mod(step, list.length))) break;
      for (let k = 0; k < count; k++) {
        const i = mod(idx[0]! + step * pos(k), list.length);
        out.push(matchCase(strs[0]!, list[i]!));
      }
      return out;
    }
    // Text with a trailing (or leading) number: "Item 1", "Q1", "1st"? -> count up.
    const parts = strs.map(splitNumber);
    if (parts.every((p) => p !== null) && parts.every((p) => p!.prefix === parts[0]!.prefix && p!.suffix === parts[0]!.suffix)) {
      const ns = parts.map((p) => p!.n);
      const step = ns.length > 1 ? (ns[ns.length - 1]! - ns[0]!) / (ns.length - 1) : 1;
      if (Number.isInteger(step)) {
        const p0 = parts[0]!;
        for (let k = 0; k < count; k++) {
          let n = ns[0]! + step * pos(k);
          if (n < 0) n = Math.abs(n);
          out.push(p0.prefix + String(n).padStart(p0.width, '0') + p0.suffix);
        }
        return out;
      }
    }
  }
  return null;
}

function mod(a: number, n: number): number {
  return ((a % n) + n) % n;
}

function clean(v: number): number {
  return +v.toPrecision(15);
}

function splitNumber(s: string): { prefix: string; n: number; suffix: string; width: number } | null {
  let m = /^(.*?)(\d+)(\D*)$/.exec(s);
  if (!m) return null;
  if (m[1] === '' && m[3] === '') return null; // pure digit text: copy
  const digits = m[2]!;
  if (digits.length > 15) return null;
  return { prefix: m[1]!, n: parseInt(digits, 10), suffix: m[3]!, width: digits.startsWith('0') ? digits.length : 0 };
}

/** Least-squares line through (i, v[i]). */
function linearFit(v: number[]): { a: number; b: number } {
  const n = v.length;
  let sx = 0, sy = 0, sxx = 0, sxy = 0;
  for (let i = 0; i < n; i++) {
    sx += i;
    sy += v[i]!;
    sxx += i * i;
    sxy += i * v[i]!;
  }
  const den = n * sxx - sx * sx;
  const b = den === 0 ? 0 : (n * sxy - sx * sy) / den;
  return { a: (sy - b * sx) / n, b };
}

type DateStep = { unit: 'day' | 'month' | 'year'; n: number };

function dateStep(v: number[]): DateStep | null {
  if (v.length === 1) return { unit: 'day', n: 1 };
  if (v.some((x) => !Number.isInteger(x))) return null;
  const d = v.map((x) => serialToDate(fromSystemSerial(x)));
  const sameDay = d.every((p) => p.day === d[0]!.day);
  if (sameDay) {
    const months = d.map((p) => p.year * 12 + p.month);
    const step = months[1]! - months[0]!;
    if (step !== 0 && months.every((m, i) => i === 0 || m - months[i - 1]! === step)) {
      return step % 12 === 0 ? { unit: 'year', n: step / 12 } : { unit: 'month', n: step };
    }
  }
  const step = v[1]! - v[0]!;
  if (v.every((x, i) => i === 0 || x - v[i - 1]! === step)) return { unit: 'day', n: step };
  return null;
}

function addDate(start: number, step: DateStep, k: number): number {
  if (step.unit === 'day') return start + step.n * k;
  const p = serialToDate(fromSystemSerial(start));
  const total = p.year * 12 + (p.month - 1) + (step.unit === 'year' ? step.n * 12 : step.n) * k;
  const y = Math.floor(total / 12);
  const m = total - y * 12 + 1;
  return toSystemSerial(dateToSerial(y, m, Math.min(p.day, daysInMonth(y, m))));
}
