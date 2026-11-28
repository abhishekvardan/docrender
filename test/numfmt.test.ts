import { describe, it, expect } from 'vitest';
import { formatValue, formatGeneral, serialToParts, isDateFormat } from '../src/adapters/sheet/numfmt';

const f = (v: unknown, code?: string, d1904 = false) => formatValue(v, code, d1904).text;

describe('Excel number formats', () => {
  it('General', () => {
    expect(formatGeneral(42)).toBe('42');
    expect(formatGeneral(0.1 + 0.2)).toBe('0.3');
    expect(formatGeneral(123456789012)).toBe('1.23457E+11');
    expect(f(true)).toBe('TRUE');
  });
  it('decimals, thousands, percent, scaling', () => {
    expect(f(1234.567, '0.00')).toBe('1234.57');
    expect(f(1234.5, '#,##0.00')).toBe('1,234.50');
    expect(f(0.1825, '0.0%')).toBe('18.3%');
    expect(f(1234567, '#,##0,')).toBe('1,235');
    expect(f(1500000, '0.0,,"M"')).toBe('1.5M');
    expect(f(5, '000')).toBe('005');
    expect(f(1.5, '#.##')).toBe('1.5');
    expect(f(0.5, '#.00')).toBe('.50');
  });
  it('currency, sections and colours', () => {
    expect(f(-48.5, '"$"#,##0.00')).toBe('-$48.50');
    expect(f(-1200, '#,##0;[Red]-#,##0')).toBe('-1,200');
    expect(formatValue(-1200, '#,##0;[Red]-#,##0').color).toBe('#ff0000');
    expect(f(-5, '0;(0)')).toBe('(5)');
    expect(f(0, '0;-0;"zero"')).toBe('zero');
    expect(f(1234.5, '[$€-407] #,##0.00')).toBe('€ 1,234.50');
    expect(f(1234.56, '_("$"* #,##0.00_)').trim()).toBe('$1,234.56'); // * fill is zero-width without a target width
  });
  it('conditions', () => {
    expect(f(150, '[>100]"big";"small"')).toBe('big');
    expect(f(50, '[>100]"big";"small"')).toBe('small');
  });
  it('scientific and fractions', () => {
    expect(f(12345, '0.00E+00')).toBe('1.23E+04');
    expect(f(0.00012, '0.0E+0')).toBe('1.2E-4');
    expect(f(1.25, '# ?/?')).toBe('1 1/4');
    expect(f(0.333, '# ??/??').trim()).toBe('1/3');
    expect(f(2.5, '# ?/2')).toBe('2 1/2');
  });
  it('text sections', () => {
    expect(f('abc', '@')).toBe('abc');
    expect(f('abc', '0;0;0;"<"@">"')).toBe('<abc>');
  });
  it('dates and times (1900 system, leap bug)', () => {
    expect(f(46022, 'yyyy-mm-dd')).toBe('2025-12-31');
    expect(f(45658, 'd-mmm-yy')).toBe('1-Jan-25');
    expect(f(45658, 'dddd, mmmm d, yyyy')).toBe('Wednesday, January 1, 2025');
    expect(f(45658.75, 'h:mm AM/PM')).toBe('6:00 PM');
    expect(f(45658.5, 'hh:mm:ss')).toBe('12:00:00');
    expect(f(1.5, '[h]:mm')).toBe('36:00');
    expect(f(0.000694444, 'mm:ss')).toBe('01:00');
    expect(f(60, 'yyyy-mm-dd')).toBe('1900-02-29');
    expect(f(61, 'yyyy-mm-dd')).toBe('1900-03-01');
    expect(f(0, 'yyyy-mm-dd', true)).toBe('1904-01-01');
    expect(isDateFormat('m/d/yyyy')).toBe(true);
    expect(isDateFormat('0.00')).toBe(false);
    expect(serialToParts(45658.999999).H).toBe(23);
  });
  it('minutes vs months disambiguation', () => {
    expect(f(45658.5104166667, 'h:mm')).toBe('12:15');
    expect(f(45658, 'mm/yyyy')).toBe('01/2025');
  });
});
