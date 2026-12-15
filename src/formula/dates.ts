/**
 * Serial date helpers for the 1900 date system, including Excel's deliberate Lotus bug:
 * serial 60 is the non-existent 1900-02-29, so serials >= 61 are offset by one day from a true calendar.
 *   serial 1  = 1900-01-01
 *   serial 59 = 1900-02-28
 *   serial 60 = 1900-02-29 (fictional)
 *   serial 61 = 1900-03-01
 * Time is the fractional part of a day.
 */

const MS_PER_DAY = 86400000;

/**
 * Days between the 1900 and 1904 date systems' epochs. The helpers in this file always speak the 1900
 * system; formula evaluation runs inside withDateSystem() so date functions can convert with
 * toSystemSerial()/fromSystemSerial() (the engine sets it from FormulaHost.date1904).
 */
export const DATE1904_OFFSET = 1462;
let systemOffset = 0;

/** Run fn with the workbook's date system active for the formula functions. */
export function withDateSystem<T>(date1904: boolean, fn: () => T): T {
  const prev = systemOffset;
  systemOffset = date1904 ? DATE1904_OFFSET : 0;
  try {
    return fn();
  } finally {
    systemOffset = prev;
  }
}

/** True while evaluating formulas of a 1904-system workbook. */
export function isDate1904Active(): boolean {
  return systemOffset !== 0;
}

/** 1900-system serial -> serial of the active date system (NaN stays NaN; negative -> NaN). */
export function toSystemSerial(serial1900: number): number {
  if (systemOffset === 0) return serial1900;
  const s = serial1900 - systemOffset;
  return s < 0 ? NaN : s;
}

/** Serial of the active date system -> 1900-system serial. */
export function fromSystemSerial(serial: number): number {
  return serial + systemOffset;
}
/** Date.UTC(1899, 11, 31): day 0 of the 1900 system (before the leap-bug offset). */
const EPOCH_UTC = Date.UTC(1899, 11, 31);

export interface DateParts {
  year: number;
  month: number; // 1-12
  day: number; // 1-31
}

export interface DateTimeParts extends DateParts {
  hour: number;
  minute: number;
  second: number;
  millisecond: number;
}

/** Leap year in the proleptic Gregorian calendar. */
export function isLeapYear(year: number): boolean {
  return (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
}

/** Days in month (1-12) for year; February 1900 has 29 days in Excel's world. */
export function daysInMonth(year: number, month: number): number {
  if (month === 2) return year === 1900 || isLeapYear(year) ? 29 : 28;
  return [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1];
}

/**
 * DATE(year, month, day) -> serial. Like Excel: years 0..1899 are added to 1900; month/day overflow rolls over
 * (month 13 = January next year, day 0 = last day of previous month). Returns NaN when outside 1900-01-00..9999-12-31.
 */
export function dateToSerial(year: number, month: number, day: number): number {
  year = Math.trunc(year);
  month = Math.trunc(month);
  day = Math.trunc(day);
  if (year < 0 || year > 9999) return NaN;
  if (year < 1900) year += 1900;
  // Excel quirk: DATE(1900,2,29) -> 60, and day-arithmetic around it counts the fictional day.
  const y = year + Math.floor((month - 1) / 12);
  const m = (((month - 1) % 12) + 12) % 12; // 0-based
  if (y === 1900 && m < 2) {
    // Jan/Feb 1900: count days directly so 1900-02-29 (and overflow past it) behaves like Excel.
    const base = m === 0 ? 0 : 31;
    const serial = base + day;
    if (serial <= 60) return serial < 0 ? NaN : serial;
    // past Feb 29 1900: serial already includes the fictional day
    return serial;
  }
  const days = Math.round((Date.UTC(y, m, 1) - EPOCH_UTC) / MS_PER_DAY) + (day - 1);
  // days counts real calendar days since 1899-12-31; serials from 1900-03-01 on are +1.
  const serial = days >= 60 ? days + 1 : days;
  if (serial < 0 || serial > 2958465) return NaN;
  return serial;
}

/** Serial -> calendar date (integer part only). serial 0 -> 1900-01-00 (reported as 1900-01-00). */
export function serialToDate(serial: number): DateParts {
  const n = Math.floor(serial);
  if (n === 60) return { year: 1900, month: 2, day: 29 };
  if (n === 0) return { year: 1900, month: 1, day: 0 };
  const days = n < 60 ? n : n - 1;
  const d = new Date(EPOCH_UTC + days * MS_PER_DAY);
  return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1, day: d.getUTCDate() };
}

/** Serial -> date and time parts (time rounded to the millisecond). */
export function serialToDateTime(serial: number): DateTimeParts {
  let dayPart = Math.floor(serial);
  let ms = Math.round((serial - dayPart) * MS_PER_DAY);
  if (ms >= MS_PER_DAY) {
    dayPart += 1;
    ms -= MS_PER_DAY;
  }
  const date = serialToDate(dayPart);
  const hour = Math.floor(ms / 3600000);
  const minute = Math.floor((ms % 3600000) / 60000);
  const second = Math.floor((ms % 60000) / 1000);
  return { ...date, hour, minute, second, millisecond: ms % 1000 };
}

/** Time of day -> fraction of a day. */
export function timeToSerial(hour: number, minute: number, second: number): number {
  return (hour * 3600 + minute * 60 + second) / 86400;
}

/** Excel WEEKDAY type 1: 1 = Sunday .. 7 = Saturday (serial 1, 1900-01-01, is reported as Sunday like Excel). */
export function weekday(serial: number): number {
  const n = Math.floor(serial);
  return ((((n - 1) % 7) + 7) % 7) + 1;
}

/** JS Date (local time) -> serial with time fraction. */
export function jsDateToSerial(d: Date): number {
  const day = dateToSerial(d.getFullYear(), d.getMonth() + 1, d.getDate());
  return day + timeToSerial(d.getHours(), d.getMinutes(), d.getSeconds() + d.getMilliseconds() / 1000);
}

/** Serial -> JS Date in local time. */
export function serialToJsDate(serial: number): Date {
  const p = serialToDateTime(serial);
  return new Date(p.year, p.month - 1, p.day, p.hour, p.minute, p.second, p.millisecond);
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

function monthIndex(word: string): number {
  return MONTHS.indexOf(word.slice(0, 3).toLowerCase()) + 1;
}

const RE_TIME = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*([ap]m?)?$/i;
const RE_ISO = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](.+))?$/;
const RE_US = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s+(.+))?$/;
const RE_DMY_NAME = /^(\d{1,2})[- ]([A-Za-z]{3,9})[- ,]+(\d{2,4})(?:\s+(.+))?$/;
const RE_MDY_NAME = /^([A-Za-z]{3,9})\.? (\d{1,2}),? (\d{2,4})(?:\s+(.+))?$/;

function parseTime(s: string): number | null {
  const m = RE_TIME.exec(s.trim());
  if (!m) return null;
  let h = parseInt(m[1], 10);
  const min = parseInt(m[2], 10);
  const sec = m[3] ? parseFloat(m[3]) : 0;
  if (min > 59 || sec >= 60) return null;
  if (m[4]) {
    if (h < 1 || h > 12) return null;
    const pm = m[4].toLowerCase().startsWith('p');
    if (h === 12) h = 0;
    if (pm) h += 12;
  }
  return timeToSerial(h, min, sec);
}

function fullYear(y: string): number {
  const n = parseInt(y, 10);
  if (y.length <= 2) return n < 30 ? 2000 + n : 1900 + n;
  return n;
}

function withTime(day: number, rest: string | undefined): number | null {
  if (!Number.isFinite(day)) return null;
  if (rest === undefined) return day;
  const t = parseTime(rest);
  return t === null ? null : day + t;
}

function validDay(y: number, m: number, d: number): boolean {
  // Text dates before 1900 are not dates in Excel (DATEVALUE -> #VALUE!, typed input stays text); the
  // DATE() function's "add 1900 to small years" rule does not apply to text.
  if (y < 1900 || y > 9999) return false;
  return m >= 1 && m <= 12 && d >= 1 && d <= daysInMonth(y, m);
}

/**
 * Parse date/time text the way Excel's DATEVALUE/coercion does for en-US: "2024-03-01", "3/1/2024", "1-Mar-2024",
 * "March 1, 2024", "13:45", "1:30 PM", optionally with a time after the date. Returns a serial or null.
 */
export function parseDateTimeText(text: string): number | null {
  const s = text.trim();
  if (s === '' || s.length > 40) return null;
  const c = s.charCodeAt(0);
  if (!((c >= 48 && c <= 57) || (c >= 65 && c <= 90) || (c >= 97 && c <= 122))) return null;
  let m = RE_ISO.exec(s);
  if (m) {
    const y = +m[1], mo = +m[2], d = +m[3];
    return validDay(y, mo, d) ? withTime(dateToSerial(y, mo, d), m[4]) : null;
  }
  m = RE_US.exec(s);
  if (m) {
    const y = fullYear(m[3]), mo = +m[1], d = +m[2];
    return validDay(y, mo, d) ? withTime(dateToSerial(y, mo, d), m[4]) : null;
  }
  m = RE_DMY_NAME.exec(s);
  if (m) {
    const mo = monthIndex(m[2]);
    const y = fullYear(m[3]), d = +m[1];
    return mo > 0 && validDay(y, mo, d) ? withTime(dateToSerial(y, mo, d), m[4]) : null;
  }
  m = RE_MDY_NAME.exec(s);
  if (m) {
    const mo = monthIndex(m[1]);
    const y = fullYear(m[3]), d = +m[2];
    return mo > 0 && validDay(y, mo, d) ? withTime(dateToSerial(y, mo, d), m[4]) : null;
  }
  return parseTime(s);
}
