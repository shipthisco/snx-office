import { describe, expect, it } from 'vitest';
import { dateToSerial, daysInMonth, parseDateTimeText, serialToDate, serialToDateTime, weekday } from './dates';

describe('1900 date system', () => {
  it('maps known dates to serials (incl. the Feb-29-1900 bug)', () => {
    expect(dateToSerial(1900, 1, 1)).toBe(1);
    expect(dateToSerial(1900, 2, 28)).toBe(59);
    expect(dateToSerial(1900, 2, 29)).toBe(60);
    expect(dateToSerial(1900, 3, 1)).toBe(61);
    expect(dateToSerial(2024, 1, 1)).toBe(45292);
    expect(dateToSerial(2000, 2, 29)).toBe(36585);
    expect(dateToSerial(9999, 12, 31)).toBe(2958465);
    expect(dateToSerial(100, 1, 1)).toBe(dateToSerial(2000, 1, 1));
    expect(dateToSerial(2023, 13, 1)).toBe(dateToSerial(2024, 1, 1));
    expect(dateToSerial(2024, 3, 0)).toBe(dateToSerial(2024, 2, 29));
    expect(Number.isNaN(dateToSerial(10000, 1, 1))).toBe(true);
  });
  it('maps serials back to dates', () => {
    expect(serialToDate(1)).toEqual({ year: 1900, month: 1, day: 1 });
    expect(serialToDate(59)).toEqual({ year: 1900, month: 2, day: 28 });
    expect(serialToDate(60)).toEqual({ year: 1900, month: 2, day: 29 });
    expect(serialToDate(61)).toEqual({ year: 1900, month: 3, day: 1 });
    expect(serialToDate(45292.75)).toEqual({ year: 2024, month: 1, day: 1 });
    for (let s = 1; s < 80000; s += 97) {
      const d = serialToDate(s);
      expect(dateToSerial(d.year, d.month, d.day)).toBe(s);
    }
  });
  it('handles time fractions and weekdays', () => {
    expect(serialToDateTime(45292.5)).toMatchObject({ year: 2024, hour: 12, minute: 0, second: 0 });
    expect(serialToDateTime(0.999999999)).toMatchObject({ year: 1900, month: 1, day: 1, hour: 0 });
    expect(weekday(1)).toBe(1); // Excel says Sunday
    expect(weekday(45292)).toBe(2); // 2024-01-01 is a Monday
    expect(daysInMonth(1900, 2)).toBe(29);
    expect(daysInMonth(2023, 2)).toBe(28);
  });
  it('parses date/time text', () => {
    expect(parseDateTimeText('2024-01-01')).toBe(45292);
    expect(parseDateTimeText('1/2/2024')).toBe(45293);
    expect(parseDateTimeText('1-Jan-2024')).toBe(45292);
    expect(parseDateTimeText('January 1, 2024')).toBe(45292);
    expect(parseDateTimeText('12:00')).toBe(0.5);
    expect(parseDateTimeText('1:30 PM')).toBeCloseTo(13.5 / 24);
    expect(parseDateTimeText('2024-01-01 06:00')).toBe(45292.25);
    expect(parseDateTimeText('2024-02-30')).toBeNull();
    expect(parseDateTimeText('hello')).toBeNull();
  });
});
