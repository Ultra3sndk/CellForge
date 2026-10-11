/**
 * Serial date conversion for both Excel date systems.
 *
 * A workbook stores dates as numbers plus a date-system flag. This module is the
 * only place that converts between those numbers and calendar fields, and it
 * deliberately works on calendar fields rather than on `Date` instants so that
 * no time zone can shift a date by a day.
 *
 * The 1900 system reproduces Excel's own defect: serial 60 is the non-existent
 * 29 February 1900, which is why serials 1-59 sit on a one-day offset relative
 * to serials 61 and later.
 */

import type { DateSystem } from './types.js';

const MS_PER_DAY = 86_400_000;

/** Calendar date fields; `day` may be 0 or 29 where Excel's 1900 system demands it. */
export interface DateParts {
  year: number;
  month: number;
  day: number;
}

/** Difference in days between the two date systems (`1900` minus `1904`). */
export const DATE_SYSTEM_OFFSET_DAYS = 1462;

const PHANTOM_LEAP_DAY_SERIAL = 60;

/**
 * Days between two calendar dates, independent of any time zone.
 *
 * @param from Earlier calendar date.
 * @param to Later calendar date.
 * @returns Whole days from `from` to `to`, negative when `to` precedes `from`.
 */
function daysBetween(from: DateParts, to: DateParts): number {
  const fromMs = Date.UTC(from.year, from.month - 1, from.day);
  const toMs = Date.UTC(to.year, to.month - 1, to.day);
  return Math.round((toMs - fromMs) / MS_PER_DAY);
}

/**
 * Converts calendar fields to an Excel serial number.
 *
 * @param parts Calendar date to convert.
 * @param system Date system of the target workbook.
 * @returns The serial number Excel would display for that date.
 * @throws RangeError when the date precedes the epoch of the system.
 */
export function partsToSerial(parts: DateParts, system: DateSystem): number {
  if (system === '1904') {
    const days = daysBetween({ year: 1904, month: 1, day: 1 }, parts);
    if (days < 0) throw new RangeError(`Date precedes the 1904 epoch: ${formatParts(parts)}`);
    return days;
  }
  if (parts.year === 1900 && parts.month === 2 && parts.day === 29) {
    return PHANTOM_LEAP_DAY_SERIAL;
  }
  const days = daysBetween({ year: 1899, month: 12, day: 30 }, parts);
  const serial = days < 61 ? days - 1 : days;
  if (serial < 0) throw new RangeError(`Date precedes the 1900 epoch: ${formatParts(parts)}`);
  return serial;
}

/**
 * Converts an Excel serial number back to calendar fields.
 *
 * @param serial Serial number as stored in the workbook.
 * @param system Date system of the workbook.
 * @returns Calendar fields; serial 60 of the 1900 system returns 29 February 1900,
 *   and serial 0 returns day 0 of January 1900, matching how Excel labels them.
 * @throws RangeError when the serial is negative or not an integer.
 */
export function serialToParts(serial: number, system: DateSystem): DateParts {
  if (!Number.isInteger(serial)) throw new RangeError(`Serial dates must be whole numbers, received ${serial}`);
  if (serial < 0) throw new RangeError(`Serial dates cannot be negative, received ${serial}`);
  if (system === '1904') {
    return fromUtcMs(Date.UTC(1904, 0, 1) + serial * MS_PER_DAY);
  }
  if (serial === PHANTOM_LEAP_DAY_SERIAL) return { year: 1900, month: 2, day: 29 };
  if (serial === 0) return { year: 1900, month: 1, day: 0 };
  const base = serial < PHANTOM_LEAP_DAY_SERIAL ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
  return fromUtcMs(base + serial * MS_PER_DAY);
}

/**
 * Converts a `Date` to an Excel serial, reading its calendar fields.
 *
 * @param date Date whose local calendar fields are converted.
 * @param system Date system of the target workbook.
 * @returns The serial number.
 */
export function dateToSerial(date: Date, system: DateSystem): number {
  return partsToSerial(
    { year: date.getFullYear(), month: date.getMonth() + 1, day: date.getDate() },
    system,
  );
}

/**
 * Converts an Excel serial to a `Date` at local midnight.
 *
 * Use this only for display or host interop; keeping serials is what preserves
 * the file's meaning.
 *
 * @param serial Serial number as stored in the workbook.
 * @param system Date system of the workbook.
 * @returns A `Date` at local midnight of the represented calendar day.
 */
export function serialToDate(serial: number, system: DateSystem): Date {
  const parts = serialToParts(serial, system);
  return new Date(parts.year, parts.month - 1, parts.day);
}

/**
 * Tests whether a number format code renders its value as a date or time.
 *
 * Literals (`"..."`), colour and condition sections (`[...]`), and escaped
 * characters (`\x`) are removed before looking for date tokens, so a format such
 * as `0" m"` is correctly reported as numeric.
 *
 * @param code Number format code, or `undefined` for the default `General`.
 * @returns `true` when the code contains date or time tokens.
 */
export function isDateFormatCode(code: string | undefined): boolean {
  if (code === undefined || code === '') return false;
  const stripped = code
    .replace(/\\./g, '')
    .replace(/"[^"]*"/g, '')
    .replace(/\[[^\]]*\]/g, '');
  return /[ymdhs]/i.test(stripped);
}

/**
 * Formats calendar fields for error messages.
 *
 * @param parts Calendar date.
 * @returns An ISO-like `YYYY-MM-DD` string, padded so day 0 stays visible.
 */
function formatParts(parts: DateParts): string {
  const month = String(parts.month).padStart(2, '0');
  const day = String(parts.day).padStart(2, '0');
  return `${parts.year}-${month}-${day}`;
}

/**
 * Reads the calendar fields of a UTC millisecond timestamp.
 *
 * @param ms Milliseconds since the Unix epoch, in UTC.
 * @returns The UTC calendar date of that instant.
 */
function fromUtcMs(ms: number): DateParts {
  const date = new Date(ms);
  return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() };
}
