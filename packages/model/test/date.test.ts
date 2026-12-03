import { describe, expect, it } from 'vitest';

import {
  DATE_SYSTEM_OFFSET_DAYS,
  dateToSerial,
  isDateFormatCode,
  partsToSerial,
  serialToDate,
  serialToParts,
} from '@cellforge/model';

describe('1900 date system', () => {
  it('numbers the epoch the way Excel does', () => {
    expect(partsToSerial({ year: 1900, month: 1, day: 1 }, '1900')).toBe(1);
    expect(partsToSerial({ year: 1900, month: 2, day: 28 }, '1900')).toBe(59);
    expect(partsToSerial({ year: 1900, month: 3, day: 1 }, '1900')).toBe(61);
  });

  it('keeps serial 60 on the leap day Excel invented', () => {
    expect(partsToSerial({ year: 1900, month: 2, day: 29 }, '1900')).toBe(60);
    expect(serialToParts(60, '1900')).toEqual({ year: 1900, month: 2, day: 29 });
  });

  it('matches published serials for modern dates', () => {
    expect(partsToSerial({ year: 2000, month: 1, day: 1 }, '1900')).toBe(36_526);
    expect(partsToSerial({ year: 2023, month: 1, day: 1 }, '1900')).toBe(44_927);
    expect(partsToSerial({ year: 2024, month: 1, day: 1 }, '1900')).toBe(45_292);
    expect(partsToSerial({ year: 1904, month: 1, day: 1 }, '1900')).toBe(1462);
  });

  it('round-trips every serial across a century', () => {
    for (let serial = 1; serial <= 60_000; serial += 1) {
      if (serial === 60) continue;
      const parts = serialToParts(serial, '1900');
      expect(partsToSerial(parts, '1900')).toBe(serial);
    }
  });

  it('labels serial 0 as day zero', () => {
    expect(serialToParts(0, '1900')).toEqual({ year: 1900, month: 1, day: 0 });
  });

  it('refuses dates before the epoch, non-existent calendar dates, and invalid numbers', () => {
    expect(() => partsToSerial({ year: 1899, month: 12, day: 29 }, '1900')).toThrow(RangeError);
    expect(() => partsToSerial({ year: 50, month: 1, day: 1 }, '1900')).toThrow(RangeError);
    expect(() => partsToSerial({ year: 1900, month: 1, day: 1 }, '1904')).toThrow(RangeError);
    expect(() => partsToSerial({ year: 2023, month: 2, day: 29 }, '1900')).toThrow(RangeError);
    expect(() => partsToSerial({ year: 1900, month: 2, day: 30 }, '1900')).toThrow(RangeError);
    expect(() => partsToSerial({ year: 2024, month: 4, day: 31 }, '1900')).toThrow(RangeError);
    expect(() => partsToSerial({ year: 2024, month: 13, day: 1 }, '1900')).toThrow(RangeError);
    expect(() => partsToSerial({ year: Number.NaN, month: 1, day: 1 }, '1900')).toThrow(RangeError);
    expect(() => partsToSerial({ year: 2024, month: 1.5, day: 1 }, '1900')).toThrow(RangeError);
    expect(() => serialToParts(-1, '1900')).toThrow(RangeError);
    expect(() => serialToParts(1.5, '1900')).toThrow(RangeError);
    expect(() => serialToParts(Number.NaN, '1900')).toThrow(RangeError);
    expect(() => serialToParts(1e15, '1900')).toThrow(RangeError);
    expect(() => serialToDate(1e15, '1900')).toThrow(RangeError);
  });
});

describe('1904 date system', () => {
  it('starts at 1 January 1904', () => {
    expect(partsToSerial({ year: 1904, month: 1, day: 1 }, '1904')).toBe(0);
    expect(partsToSerial({ year: 1904, month: 1, day: 2 }, '1904')).toBe(1);
    expect(serialToParts(0, '1904')).toEqual({ year: 1904, month: 1, day: 1 });
  });

  it('is offset from the 1900 system by the documented number of days', () => {
    const parts = { year: 2024, month: 1, day: 1 };
    expect(partsToSerial(parts, '1900') - partsToSerial(parts, '1904')).toBe(DATE_SYSTEM_OFFSET_DAYS);
  });

  it('has no leap day anomaly', () => {
    expect(partsToSerial({ year: 1904, month: 2, day: 29 }, '1904')).toBe(59);
    expect(serialToParts(59, '1904')).toEqual({ year: 1904, month: 2, day: 29 });
  });
});

describe('JavaScript Date interop', () => {
  it('reads local calendar fields, never the instant, and rejects Invalid Date', () => {
    const date = new Date(2024, 0, 1, 23, 30);
    expect(dateToSerial(date, '1900')).toBe(45_292);
    expect(serialToDate(45_292, '1900').getFullYear()).toBe(2024);
    expect(serialToDate(45_292, '1900').getMonth()).toBe(0);
    expect(serialToDate(45_292, '1900').getDate()).toBe(1);
    expect(() => dateToSerial(new Date('not-a-date'), '1900')).toThrow(RangeError);
  });
});

describe('date format detection', () => {
  it('recognizes date, time, and elapsed duration tokens', () => {
    expect(isDateFormatCode('dd/mm/yyyy')).toBe(true);
    expect(isDateFormatCode('yyyy-mm-dd hh:mm')).toBe(true);
    expect(isDateFormatCode('[$-409]d\\-mmm\\-yy;@')).toBe(true);
    expect(isDateFormatCode('h:mm AM/PM')).toBe(true);
    expect(isDateFormatCode('[h]:mm:ss')).toBe(true);
    expect(isDateFormatCode('[h]')).toBe(true);
    expect(isDateFormatCode('[m]')).toBe(true);
    expect(isDateFormatCode('[ss]')).toBe(true);
  });

  it('ignores literals, spacing/fill markers, and section modifiers', () => {
    expect(isDateFormatCode('#,##0.00')).toBe(false);
    expect(isDateFormatCode('0" m"')).toBe(false);
    expect(isDateFormatCode('[Red]0.00')).toBe(false);
    expect(isDateFormatCode('#,##0_d')).toBe(false);
    expect(isDateFormatCode('#,##0*m')).toBe(false);
    expect(isDateFormatCode('0"\\\\"0"m"')).toBe(false);
    expect(isDateFormatCode('0"a[h]b"')).toBe(false);
    expect(isDateFormatCode(undefined)).toBe(false);
    expect(isDateFormatCode('General')).toBe(false);
  });
});
