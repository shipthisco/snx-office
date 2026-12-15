import { describe, expect, it } from 'vitest';
import { approxFraction, fixedParts, formatGeneral, formatNumber, formatText, formatValue, isDateTimeFormat } from './numfmt';
import { dateToSerial } from './dates';

const f = (n: number, code: string): string => formatNumber(n, code).text;

describe('numfmt: General', () => {
  it('fits Excel cell General', () => {
    expect(formatGeneral(0)).toBe('0');
    expect(formatGeneral(42)).toBe('42');
    expect(formatGeneral(-2.5)).toBe('-2.5');
    expect(formatGeneral(1 / 3)).toBe('0.333333333');
    expect(formatGeneral(0.1 + 0.2)).toBe('0.3');
    expect(formatGeneral(12345678901)).toBe('12345678901');
    expect(formatGeneral(123456789012)).toBe('1.23457E+11');
    expect(formatGeneral(0.0001)).toBe('0.0001');
    expect(formatGeneral(0.00001)).toBe('1E-05');
    expect(formatGeneral(123.456789123)).toBe('123.4567891');
  });
  it('rounds half-up on decimal digits', () => {
    expect(fixedParts(1.005, 2)).toEqual(['1', '01']);
    expect(fixedParts(2.5, 0)).toEqual(['3', '']);
    expect(fixedParts(9.999, 2)).toEqual(['10', '00']);
    expect(fixedParts(0.0004, 3)).toEqual(['0', '000']);
    expect(fixedParts(1e21, 0)).toEqual(['1000000000000000000000', '']);
  });
});

describe('numfmt: numbers', () => {
  it('handles 0 # ? and decimals', () => {
    expect(f(1234.567, '0')).toBe('1235');
    expect(f(1234.567, '0.00')).toBe('1234.57');
    expect(f(0.5, '#.##')).toBe('.5');
    expect(f(0.5, '0.##')).toBe('0.5');
    expect(f(5, '000')).toBe('005');
    expect(f(1.5, '0.0?')).toBe('1.5 ');
    expect(f(12, '#.00')).toBe('12.00');
    expect(f(0, '#')).toBe('');
    expect(f(-0.4, '0')).toBe('-0');
  });
  it('handles thousands and scaling commas', () => {
    expect(f(1234567.891, '#,##0.00')).toBe('1,234,567.89');
    expect(f(-1234, '#,##0')).toBe('-1,234');
    expect(f(123, '#,##0')).toBe('123');
    expect(f(0, '#,##0')).toBe('0');
    expect(f(1234567, '#,##0,')).toBe('1,235');
    expect(f(1234567, '0.0,,"M"')).toBe('1.2M');
  });
  it('handles percent and scientific', () => {
    expect(f(0.256, '0%')).toBe('26%');
    expect(f(0.256, '0.0%')).toBe('25.6%');
    expect(f(12345, '0.00E+00')).toBe('1.23E+04');
    expect(f(0.000123, '0.00E+00')).toBe('1.23E-04');
    expect(f(12345, '##0.0E+0')).toBe('12.3E+3');
    expect(f(0, '0.00E+00')).toBe('0.00E+00');
    expect(f(9.999, '0.0E+0')).toBe('1.0E+1');
  });
  it('handles sections, colours and conditions', () => {
    expect(formatNumber(-5, '0;[Red](0)')).toEqual({ text: '(5)', color: '#FF0000' });
    expect(f(0, '0;-0;"zero"')).toBe('zero');
    expect(f(-5, '0;;')).toBe('');
    expect(f(5, '[>100]"big";[<=100]"small"')).toBe('small');
    expect(f(500, '[>100]"big";[<=100]"small"')).toBe('big');
    expect(formatNumber(3, '[Color10]0').color).toBe('#008000');
    expect(f(-1234.5, '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)')).toBe(' (1,234.50)');
    expect(f(0, '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)')).toBe(' -   ');
    expect(f(1234.5, '"$"#,##0.00')).toBe('$1,234.50');
    expect(f(-1234.5, '"$"#,##0.00')).toBe('-$1,234.50');
    expect(f(1234.5, '[$€-407] #,##0.00')).toBe('€ 1,234.50');
  });
  it('reports fill position', () => {
    const r = formatNumber(5, '"$"* 0');
    expect(r.text).toBe('$5');
    expect(r.fill).toEqual({ char: ' ', at: 1 });
  });
  it('handles literals and phone-style layouts', () => {
    expect(f(5551234567, '(000) 000-0000')).toBe('(555) 123-4567');
    expect(f(12, '0 "units"')).toBe('12 units');
    expect(f(12, '0\\x')).toBe('12x');
  });
  it('handles fractions', () => {
    expect(f(1.5, '# ?/?')).toBe('1 1/2');
    expect(f(0.75, '# ?/?')).toBe(' 3/4');
    expect(f(3.14159, '# ??/??')).toBe('3 14/99');
    expect(f(0.3, '?/8')).toBe('2/8');
    expect(f(2, '# ?/?')).toBe('2    ');
    expect(f(1.25, '?/?')).toBe('5/4');
    expect(approxFraction(0.333333, 9)).toEqual([1, 3]);
    expect(approxFraction(3.14159265, 999)).toEqual([355, 113]);
  });
});

describe('numfmt: dates and times', () => {
  it('shows negative times as #### in the 1900 system and signed elapsed durations in 1904', () => {
    expect(formatNumber(-1.5, '[h]:mm').text).toBe('#'.repeat(11));
    expect(formatNumber(-1.5, '[h]:mm', { date1904: true }).text).toBe('-36:00');
    expect(formatNumber(-0.25, '[mm]:ss', { date1904: true }).text).toBe('-360:00');
    expect(formatNumber(-1, 'h:mm').text).toBe('#'.repeat(11));
    expect(formatNumber(-1, 'yyyy-mm-dd').text).toBe('#'.repeat(11));
  });

  const d = dateToSerial(2024, 3, 5) + (14 * 3600 + 7 * 60 + 9) / 86400;
  it('formats date parts', () => {
    expect(f(d, 'yyyy-mm-dd')).toBe('2024-03-05');
    expect(f(d, 'm/d/yy')).toBe('3/5/24');
    expect(f(d, 'mmm d, yyyy')).toBe('Mar 5, 2024');
    expect(f(d, 'mmmm')).toBe('March');
    expect(f(d, 'mmmmm')).toBe('M');
    expect(f(d, 'ddd dddd')).toBe('Tue Tuesday');
    expect(f(d, 'd-mmm-yy')).toBe('5-Mar-24');
  });
  it('formats times', () => {
    expect(f(d, 'h:mm:ss')).toBe('14:07:09');
    expect(f(d, 'hh:mm AM/PM')).toBe('02:07 PM');
    expect(f(d, 'h:mm a/p')).toBe('2:07 p');
    expect(f(d, 'mm:ss')).toBe('07:09');
    expect(f(0.5 + 0.25 / 86400, 'h:mm:ss.00')).toBe('12:00:00.25');
    expect(f(1.5, '[h]:mm')).toBe('36:00');
    expect(f(1 / 24 / 60 * 90.5, '[mm]:ss')).toBe('90:30');
    expect(f(0.99999999, 'h:mm:ss')).toBe('0:00:00');
    expect(f(d, 'yyyy-mm-dd hh:mm')).toBe('2024-03-05 14:07');
  });
  it('handles negative and system formats', () => {
    expect(f(-1, 'yyyy-mm-dd')).toMatch(/^#+$/);
    expect(f(dateToSerial(2024, 1, 1), '[$-F800]')).toBe('Monday, January 1, 2024');
    expect(formatNumber(0, 'yyyy-mm-dd', { date1904: true }).text).toBe('1904-01-01');
  });
  it('detects date formats', () => {
    expect(isDateTimeFormat('m/d/yyyy')).toBe(true);
    expect(isDateTimeFormat('[h]:mm')).toBe(true);
    expect(isDateTimeFormat('0.00E+00')).toBe(false);
    expect(isDateTimeFormat('#,##0')).toBe(false);
    expect(isDateTimeFormat('General')).toBe(false);
  });
});

describe('numfmt: text and other values', () => {
  it('uses the text section', () => {
    expect(formatText('abc', '0;-0;0;"<"@">"').text).toBe('<abc>');
    expect(formatText('abc', '"Name: "@').text).toBe('Name: abc');
    expect(formatText('abc', '0.00').text).toBe('abc');
    expect(f(5, '@')).toBe('5');
  });
  it('formats booleans, errors, blanks', () => {
    expect(formatValue(true, '0.00').text).toBe('TRUE');
    expect(formatValue(null, '0.00').text).toBe('');
  });
  it('is fast (cached compile)', () => {
    const t0 = performance.now();
    for (let i = 0; i < 100000; i++) formatNumber(i * 1.37, '#,##0.00');
    expect(performance.now() - t0).toBeLessThan(1500);
  });
});
