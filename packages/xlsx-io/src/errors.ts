/**
 * Translation between Excel error literals and the numeric codes files use.
 *
 * A spreadsheet file stores a classic error as a small integer, not as the text
 * the user sees: `#DIV/0!` is 7, `#N/A` is 42. Reading without that translation
 * silently turns an error into a number, and writing without it turns an error
 * into a literal string Excel refuses to recalculate.
 *
 * The eight codes below are the classic set defined by the file format. The
 * errors added since Excel 2010 have no code, and Excel itself writes them as
 * the literal text in a cell typed `e` — `<c t="e"><v>#SPILL!</v></c>`. That is
 * what this application writes too, so nothing is lost, and the writer says
 * nothing rather than warning about a loss that does not happen.
 */

import { EXCEL_ERROR_VALUES, isErrorValue, type ErrorValue } from '@cellforge/model';

/** Codes defined by the file format, keyed by the error text. */
const LEGACY_ERROR_CODES: Record<string, number> = {
  '#NULL!': 0x00,
  '#DIV/0!': 0x07,
  '#VALUE!': 0x0f,
  '#REF!': 0x17,
  '#NAME?': 0x1d,
  '#NUM!': 0x24,
  '#N/A': 0x2a,
  '#GETTING_DATA': 0x2b,
};

/** Reverse lookup, built once. */
const ERROR_BY_CODE = new Map<number, ErrorValue>(
  Object.entries(LEGACY_ERROR_CODES).map(([text, code]) => [code, text as ErrorValue]),
);

/**
 * Reports the numeric code of an error value.
 *
 * @param value Error text.
 * @returns The code, or `undefined` for an error with no numeric form.
 */
export function errorCodeOf(value: string): number | undefined {
  return LEGACY_ERROR_CODES[value];
}

/**
 * Reports the error value a numeric code stands for.
 *
 * @param code Numeric code read from a file.
 * @returns The error text, or `undefined` when the code is not an error.
 */
export function errorTextOf(code: number): ErrorValue | undefined {
  return ERROR_BY_CODE.get(code);
}

/**
 * Reports whether text carries no numeric form and must be written literally.
 *
 * @param value Value to test.
 * @returns `true` for a modern error such as `#SPILL!`.
 */
export function isCodeLessError(value: unknown): value is ErrorValue {
  return isErrorValue(value) && LEGACY_ERROR_CODES[value] === undefined;
}

/** Every error the application can name, exposed for report copy. */
export const KNOWN_ERROR_VALUES = EXCEL_ERROR_VALUES;
