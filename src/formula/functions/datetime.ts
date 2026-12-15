/**
 * Date & time: DATE, TIME, YEAR, MONTH, DAY, HOUR, MINUTE, SECOND, WEEKDAY, WEEKNUM, ISOWEEKNUM, EDATE, EOMONTH,
 * DATEDIF, DAYS, DAYS360, NETWORKDAYS(.INTL), WORKDAY(.INTL), DATEVALUE, TIMEVALUE, YEARFRAC.
 * (TODAY and NOW live in core.ts.) Serials use the 1900 system from ../dates, including the 1900 leap-year bug.
 * Workday functions are O(weeks/7 + log holidays): whole weeks are skipped arithmetically.
 */
import { FormulaError, type Scalar } from '../types';
import { ERR, Ref, toNumber, type Value } from '../values';
import {
  dateToSerial as dateToSerial1900,
  daysInMonth,
  fromSystemSerial,
  isLeapYear,
  parseDateTimeText as parseDateTimeText1900,
  serialToDate as serialToDate1900,
  toSystemSerial,
  weekday as weekday1900,
  type DateParts,
} from '../dates';

// Serials seen and produced by these functions use the workbook's date system (1900 or 1904).
const dateToSerial = (y: number, m: number, d: number): number => toSystemSerial(dateToSerial1900(y, m, d));
const serialToDate = (serial: number): DateParts => serialToDate1900(fromSystemSerial(serial));
const weekday = (serial: number): number => weekday1900(fromSystemSerial(serial));
const parseDateTimeText = (text: string): number | null => {
  const n = parseDateTimeText1900(text);
  if (n === null || n < 1) return n; // pure times are not dates
  const s = toSystemSerial(n);
  return Number.isNaN(s) ? null : s;
};
import { registerFunctions, type FnContext } from './registry';

const MAX_SERIAL = 2958465; // 9999-12-31

/** Numeric date argument (text dates are parsed), validated to the serial range and truncated. */
function serialOf(v: Value): number | FormulaError {
  const n = toNumber(v as Scalar);
  if (n instanceof FormulaError) return n;
  if (n < 0 || n > MAX_SERIAL + 0.99999999) return ERR.NUM;
  return n;
}

function dayOf(v: Value): number | FormulaError {
  const n = serialOf(v);
  return n instanceof FormulaError ? n : Math.floor(n);
}

function intOf(v: Value): number | FormulaError {
  const n = toNumber(v as Scalar);
  return n instanceof FormulaError ? n : Math.trunc(n);
}

function checked(serial: number): number | FormulaError {
  return Number.isFinite(serial) && serial >= 0 && serial <= MAX_SERIAL ? serial : ERR.NUM;
}

/** Seconds of the day, rounded to the nearest second (Excel's HOUR/MINUTE/SECOND). */
function secondsOfDay(v: Value): number | FormulaError {
  const n = serialOf(v);
  if (n instanceof FormulaError) return n;
  const s = Math.round((n - Math.floor(n)) * 86400);
  return s >= 86400 ? 0 : s;
}

/** 0 = Sunday .. 6 = Saturday. */
function dow(serial: number): number {
  return weekday(serial) - 1;
}

function weekdayOf(serial: number, type: number): number | FormulaError {
  const d = dow(serial);
  if (type === 1) return d + 1;
  if (type === 2) return ((d + 6) % 7) + 1;
  if (type === 3) return (d + 6) % 7;
  if (type >= 11 && type <= 17) return ((d - ((type - 10) % 7) + 7) % 7) + 1;
  return ERR.NUM;
}

export function isoWeekNum(serial: number): number {
  const isoDow = ((dow(serial) + 6) % 7) + 1; // Mon=1..Sun=7
  const thursday = serial - isoDow + 4;
  const y = serialToDate(thursday).year;
  return Math.floor((thursday - dateToSerial(y, 1, 1)) / 7) + 1;
}

function weekNum(serial: number, type: number): number | FormulaError {
  if (type === 21) return isoWeekNum(serial);
  let start: number; // first day of week, 0 = Sunday
  if (type === 1 || type === 17) start = 0;
  else if (type === 2 || type === 11) start = 1;
  else if (type >= 12 && type <= 16) start = type - 10;
  else return ERR.NUM;
  const y = serialToDate(serial).year;
  const jan1 = dateToSerial(y, 1, 1);
  const offset = (dow(jan1) - start + 7) % 7;
  return Math.floor((serial - jan1 + offset) / 7) + 1;
}

function addMonths(serial: number, months: number, endOfMonth: boolean): number | FormulaError {
  const p = serialToDate(serial);
  const total = p.year * 12 + (p.month - 1) + months;
  const y = Math.floor(total / 12);
  const m = (total % 12) + 1;
  if (y < 1900 || y > 9999) return ERR.NUM;
  const d = endOfMonth ? daysInMonth(y, m) : Math.min(p.day, daysInMonth(y, m));
  return checked(dateToSerial(y, m, d));
}

function datedif(s: number, e: number, unit: string): number | FormulaError {
  if (s > e) return ERR.NUM;
  const a = serialToDate(s);
  const b = serialToDate(e);
  const months = (b.year - a.year) * 12 + (b.month - a.month) - (b.day < a.day ? 1 : 0);
  switch (unit.toUpperCase()) {
    case 'D':
      return e - s;
    case 'M':
      return months;
    case 'Y':
      return Math.floor(months / 12);
    case 'YM':
      return months % 12;
    case 'MD': {
      if (b.day >= a.day) return b.day - a.day;
      const pm = b.month === 1 ? 12 : b.month - 1;
      const py = b.month === 1 ? b.year - 1 : b.year;
      return daysInMonth(py, pm) - a.day + b.day;
    }
    case 'YD': {
      let start = dateToSerial(b.year, a.month, Math.min(a.day, daysInMonth(b.year, a.month)));
      if (start > e) start = dateToSerial(b.year - 1, a.month, Math.min(a.day, daysInMonth(b.year - 1, a.month)));
      return e - start;
    }
    default:
      return ERR.NUM;
  }
}

function isLastOfFeb(p: { year: number; month: number; day: number }): boolean {
  return p.month === 2 && p.day === daysInMonth(p.year, 2);
}

function days360(s: number, e: number, european: boolean): number {
  const a = serialToDate(s);
  const b = serialToDate(e);
  let d1 = a.day;
  let d2 = b.day;
  if (european) {
    if (d1 === 31) d1 = 30;
    if (d2 === 31) d2 = 30;
  } else {
    if (d1 === 31 || isLastOfFeb(a)) d1 = 30;
    if (d2 === 31 && d1 >= 30) d2 = 30;
  }
  return (b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1);
}

function yearFrac(s: number, e: number, basis: number): number | FormulaError {
  if (s > e) [s, e] = [e, s];
  const a = serialToDate(s);
  const b = serialToDate(e);
  switch (basis) {
    case 0: {
      let d1 = a.day;
      let d2 = b.day;
      if (d1 === 31 && d2 === 31) {
        d1 = 30;
        d2 = 30;
      } else if (d1 === 31) d1 = 30;
      else if (d1 === 30 && d2 === 31) d2 = 30;
      else if (isLastOfFeb(a) && isLastOfFeb(b)) {
        d1 = 30;
        d2 = 30;
      } else if (isLastOfFeb(a)) d1 = 30;
      return ((b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)) / 360;
    }
    case 1: {
      const withinYear = a.year === b.year || (b.year === a.year + 1 && (a.month > b.month || (a.month === b.month && a.day >= b.day)));
      if (withinYear) {
        let denom = 365;
        if (a.year === b.year) denom = isLeapYear(a.year) ? 366 : 365;
        else if ((isLeapYear(a.year) && dateToSerial(a.year, 2, 29) >= s) || (isLeapYear(b.year) && dateToSerial(b.year, 2, 29) <= e)) denom = 366;
        return (e - s) / denom;
      }
      const years = b.year - a.year + 1;
      const total = dateToSerial(b.year + 1, 1, 1) - dateToSerial(a.year, 1, 1);
      return (e - s) / (total / years);
    }
    case 2:
      return (e - s) / 360;
    case 3:
      return (e - s) / 365;
    case 4: {
      const d1 = Math.min(a.day, 30);
      const d2 = Math.min(b.day, 30);
      return ((b.year - a.year) * 360 + (b.month - a.month) * 30 + (d2 - d1)) / 360;
    }
    default:
      return ERR.NUM;
  }
}

// ---- workdays -----------------------------------------------------------------------------------------------

/** weekend[d] for d = 0 (Sunday) .. 6 (Saturday). */
function weekendMask(v: Scalar | undefined): boolean[] | FormulaError {
  const mask = [false, false, false, false, false, false, false];
  if (v === undefined || v === null) v = 1;
  if (typeof v === 'string') {
    if (!/^[01]{7}$/.test(v) || v === '1111111') return ERR.VALUE;
    for (let i = 0; i < 7; i++) mask[(i + 1) % 7] = v[i] === '1'; // string starts on Monday
    return mask;
  }
  const n = toNumber(v);
  if (n instanceof FormulaError) return n;
  const code = Math.trunc(n);
  if (code >= 1 && code <= 7) {
    // 1: Sat+Sun, 2: Sun+Mon, ... 7: Fri+Sat
    mask[(code + 5) % 7] = true;
    mask[(code + 6) % 7] = true;
  } else if (code >= 11 && code <= 17) mask[code - 11] = true; // 11: Sunday only .. 17: Saturday only
  else return ERR.NUM;
  return mask;
}

/** Sorted unique holiday serials, or an error. */
function holidaysOf(v: Value | undefined, ctx: FnContext): number[] | FormulaError {
  if (v === undefined || v === null) return [];
  const out: number[] = [];
  let error: FormulaError | null = null;
  const visit = (x: Scalar): boolean => {
    if (x === null) return true;
    const n = typeof x === 'string' ? parseDateTimeText(x) : toNumber(x);
    if (n === null || n instanceof FormulaError) {
      error = n === null ? ERR.VALUE : n;
      return false;
    }
    if (n < 0 || n > MAX_SERIAL) {
      error = ERR.NUM;
      return false;
    }
    out.push(Math.floor(n));
    return true;
  };
  if (v instanceof Ref || Array.isArray(v)) ctx.forEach(v, visit);
  else visit(v);
  if (error) return error;
  out.sort((a, b) => a - b);
  return out.filter((x, i) => i === 0 || x !== out[i - 1]);
}

/** Count of sorted values within [lo, hi]. */
function countBetween(sorted: number[], lo: number, hi: number): number {
  const lower = (x: number): number => {
    let a = 0;
    let b = sorted.length;
    while (a < b) {
      const m = (a + b) >>> 1;
      if (sorted[m] < x) a = m + 1;
      else b = m;
    }
    return a;
  };
  return lower(hi + 1) - lower(lo);
}

function networkDays(s: number, e: number, mask: boolean[], hol: number[]): number {
  const sign = s > e ? -1 : 1;
  if (s > e) [s, e] = [e, s];
  const perWeek = mask.filter((w) => !w).length;
  const span = e - s + 1;
  const weeks = Math.floor(span / 7);
  let n = weeks * perWeek;
  for (let d = s + weeks * 7; d <= e; d++) if (!mask[dow(d)]) n++;
  for (const h of hol) if (h >= s && h <= e && !mask[dow(h)]) n--;
  return sign * n;
}

function workday(start: number, days: number, mask: boolean[], hol: number[]): number | FormulaError {
  const perWeek = mask.filter((w) => !w).length;
  const dir = days < 0 ? -1 : 1;
  let left = Math.abs(days);
  let d = start;
  while (left > 0) {
    if (left > perWeek) {
      // skip whole weeks, then add back one day per working-day holiday inside the skipped span
      const weeks = Math.floor((left - 1) / perWeek);
      const lo = dir > 0 ? d + 1 : d - weeks * 7;
      const hi = dir > 0 ? d + weeks * 7 : d - 1;
      d += dir * weeks * 7;
      left -= weeks * perWeek;
      left += workingHolidays(hol, lo, hi, mask);
      if (d < 0 || d > MAX_SERIAL) return ERR.NUM;
      continue;
    }
    d += dir;
    if (d < 0 || d > MAX_SERIAL) return ERR.NUM;
    if (!mask[dow(d)] && countBetween(hol, d, d) === 0) left--;
  }
  return checked(d);
}

function workingHolidays(sorted: number[], lo: number, hi: number, mask: boolean[]): number {
  if (!sorted.length) return 0;
  let n = 0;
  for (const h of sorted) {
    if (h > hi) break;
    if (h >= lo && !mask[dow(h)]) n++;
  }
  return n;
}

function workdayFn(intl: boolean) {
  return (args: Value[], ctx: FnContext): Value => {
    const s = dayOf(ctx.scalar(args[0]));
    if (s instanceof FormulaError) return s;
    const n = intOf(ctx.scalar(args[1]));
    if (n instanceof FormulaError) return n;
    const mask = weekendMask(intl && args.length > 2 && !ctx.isMissing(2) ? ctx.scalar(args[2]) : undefined);
    if (mask instanceof FormulaError) return mask;
    const hol = holidaysOf(args[intl ? 3 : 2], ctx);
    if (hol instanceof FormulaError) return hol;
    return workday(s, n, mask, hol);
  };
}

function networkDaysFn(intl: boolean) {
  return (args: Value[], ctx: FnContext): Value => {
    const s = dayOf(ctx.scalar(args[0]));
    if (s instanceof FormulaError) return s;
    const e = dayOf(ctx.scalar(args[1]));
    if (e instanceof FormulaError) return e;
    const mask = weekendMask(intl && args.length > 2 && !ctx.isMissing(2) ? ctx.scalar(args[2]) : undefined);
    if (mask instanceof FormulaError) return mask;
    const hol = holidaysOf(args[intl ? 3 : 2], ctx);
    if (hol instanceof FormulaError) return hol;
    return networkDays(s, e, mask, hol);
  };
}

function optType(args: Value[], i: number, dflt: number): number | FormulaError {
  return args.length > i && args[i] !== null ? intOf(args[i]) : dflt;
}

registerFunctions({
  DATE: {
    minArgs: 3,
    lift: true,
    fn: ([y, m, d]) => {
      const yy = intOf(y);
      if (yy instanceof FormulaError) return yy;
      const mm = intOf(m);
      if (mm instanceof FormulaError) return mm;
      const dd = intOf(d);
      if (dd instanceof FormulaError) return dd;
      if (yy < 0 || yy > 9999) return ERR.NUM;
      return checked(dateToSerial(yy, mm, dd));
    },
  },
  TIME: {
    minArgs: 3,
    lift: true,
    fn: ([h, m, s]) => {
      const parts = [intOf(h), intOf(m), intOf(s)];
      for (const p of parts) if (p instanceof FormulaError) return p;
      const [hh, mm, ss] = parts as number[];
      if (hh > 32767 || mm > 32767 || ss > 32767) return ERR.NUM;
      const total = hh * 3600 + mm * 60 + ss;
      if (total < 0) return ERR.NUM;
      return (total % 86400) / 86400;
    },
  },
  YEAR: { minArgs: 1, lift: true, fn: ([v]) => mapDay(v, (d) => serialToDate(d).year) },
  MONTH: { minArgs: 1, lift: true, fn: ([v]) => mapDay(v, (d) => serialToDate(d).month) },
  DAY: { minArgs: 1, lift: true, fn: ([v]) => mapDay(v, (d) => serialToDate(d).day) },
  HOUR: { minArgs: 1, lift: true, fn: ([v]) => mapSec(v, (s) => Math.floor(s / 3600)) },
  MINUTE: { minArgs: 1, lift: true, fn: ([v]) => mapSec(v, (s) => Math.floor((s % 3600) / 60)) },
  SECOND: { minArgs: 1, lift: true, fn: ([v]) => mapSec(v, (s) => s % 60) },
  WEEKDAY: {
    minArgs: 1,
    maxArgs: 2,
    lift: true,
    fn: (args) => {
      const d = dayOf(args[0]);
      if (d instanceof FormulaError) return d;
      const t = optType(args, 1, 1);
      return t instanceof FormulaError ? t : weekdayOf(d, t);
    },
  },
  WEEKNUM: {
    minArgs: 1,
    maxArgs: 2,
    lift: true,
    fn: (args) => {
      const d = dayOf(args[0]);
      if (d instanceof FormulaError) return d;
      const t = optType(args, 1, 1);
      return t instanceof FormulaError ? t : weekNum(d, t);
    },
  },
  ISOWEEKNUM: { minArgs: 1, lift: true, fn: ([v]) => mapDay(v, isoWeekNum) },
  EDATE: {
    minArgs: 2,
    lift: true,
    fn: ([s, m]) => {
      const d = dayOf(s);
      if (d instanceof FormulaError) return d;
      const n = intOf(m);
      return n instanceof FormulaError ? n : addMonths(d, n, false);
    },
  },
  EOMONTH: {
    minArgs: 2,
    lift: true,
    fn: ([s, m]) => {
      const d = dayOf(s);
      if (d instanceof FormulaError) return d;
      const n = intOf(m);
      return n instanceof FormulaError ? n : addMonths(d, n, true);
    },
  },
  DATEDIF: {
    minArgs: 3,
    lift: true,
    fn: ([s, e, u]) => {
      const a = dayOf(s);
      if (a instanceof FormulaError) return a;
      const b = dayOf(e);
      if (b instanceof FormulaError) return b;
      if (u instanceof FormulaError) return u;
      return datedif(a, b, String(u ?? ''));
    },
  },
  DAYS: {
    minArgs: 2,
    lift: true,
    fn: ([e, s]) => {
      const b = dayOf(e);
      if (b instanceof FormulaError) return b;
      const a = dayOf(s);
      return a instanceof FormulaError ? a : b - a;
    },
  },
  DAYS360: {
    minArgs: 2,
    maxArgs: 3,
    lift: true,
    fn: (args) => {
      const a = dayOf(args[0]);
      if (a instanceof FormulaError) return a;
      const b = dayOf(args[1]);
      if (b instanceof FormulaError) return b;
      const m = args.length > 2 ? toNumber(args[2] as Scalar) : 0;
      if (m instanceof FormulaError) return m;
      return days360(a, b, m !== 0);
    },
  },
  YEARFRAC: {
    minArgs: 2,
    maxArgs: 3,
    lift: true,
    fn: (args) => {
      const a = dayOf(args[0]);
      if (a instanceof FormulaError) return a;
      const b = dayOf(args[1]);
      if (b instanceof FormulaError) return b;
      const basis = optType(args, 2, 0);
      return basis instanceof FormulaError ? basis : yearFrac(a, b, basis);
    },
  },
  NETWORKDAYS: { minArgs: 2, maxArgs: 3, arrayArgs: true, fn: networkDaysFn(false) },
  'NETWORKDAYS.INTL': { minArgs: 2, maxArgs: 4, arrayArgs: true, fn: networkDaysFn(true) },
  WORKDAY: { minArgs: 2, maxArgs: 3, arrayArgs: true, fn: workdayFn(false) },
  'WORKDAY.INTL': { minArgs: 2, maxArgs: 4, arrayArgs: true, fn: workdayFn(true) },
  DATEVALUE: {
    minArgs: 1,
    lift: true,
    fn: ([v]) => {
      if (v instanceof FormulaError) return v;
      if (typeof v !== 'string') return ERR.VALUE;
      const n = parseDateTimeText(v);
      return n === null ? ERR.VALUE : checked(Math.floor(n));
    },
  },
  TIMEVALUE: {
    minArgs: 1,
    lift: true,
    fn: ([v]) => {
      if (v instanceof FormulaError) return v;
      if (typeof v !== 'string') return ERR.VALUE;
      const n = parseDateTimeText(v);
      return n === null ? ERR.VALUE : n - Math.floor(n);
    },
  },
});

function mapDay(v: Value, f: (day: number) => number): Scalar {
  const d = dayOf(v);
  return d instanceof FormulaError ? d : f(d);
}

function mapSec(v: Value, f: (sec: number) => number): Scalar {
  const s = secondsOfDay(v);
  return s instanceof FormulaError ? s : f(s);
}
