/**
 * Value-level helpers for cells.
 *
 * These functions decide how a JavaScript value becomes a cell, and how a cell
 * renders as plain text when no Excel-provided display string is available.
 */

import { EXCEL_ERROR_VALUES, type CellModel, type CellType, type ErrorValue } from './types.js';

/**
 * Tests whether a string is one of Excel's error values.
 *
 * @param value Candidate value.
 * @returns `true` when the value renders as an error.
 */
export function isErrorValue(value: unknown): value is ErrorValue {
  return typeof value === 'string' && (EXCEL_ERROR_VALUES as readonly string[]).includes(value);
}

/**
 * Determines the cell type a JavaScript value maps to.
 *
 * JavaScript `Date` instances are rejected on purpose: Excel dates are serial
 * numbers interpreted through a number format, and converting through `Date`
 * introduces time-zone drift. Use `dateToSerial` instead.
 *
 * @param value Value to classify.
 * @returns The cell type, or `undefined` when the value means "empty cell".
 * @throws TypeError when the value is a `Date` or a non-finite number.
 */
export function inferCellType(value: unknown): CellType | undefined {
  if (value === null || value === undefined || value === '') return value === '' ? 's' : undefined;
  if (value instanceof Date) {
    throw new TypeError('Date values are not stored directly; convert with dateToSerial() first');
  }
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new TypeError(`Cell numbers must be finite, received ${value}`);
    return 'n';
  }
  if (typeof value === 'boolean') return 'b';
  if (typeof value === 'string') return isErrorValue(value) ? 'e' : 's';
  throw new TypeError(`Unsupported cell value: ${typeof value}`);
}

/**
 * Builds a cell from a JavaScript value.
 *
 * @param value Value to store; `null` and `undefined` produce no cell.
 * @param options `z` sets the number format, `s` the style index.
 * @returns The new cell, or `undefined` when the value is empty.
 */
export function toCellModel(
  value: unknown,
  options: { z?: string; s?: number } = {},
): CellModel | undefined {
  const type = inferCellType(value);
  if (type === undefined) return undefined;
  const cell: CellModel = { t: type };
  if (value !== null && value !== undefined) cell.v = value as number | string | boolean;
  if (options.z !== undefined) cell.z = options.z;
  if (options.s !== undefined) cell.s = options.s;
  return cell;
}

/**
 * Renders a cell as plain text without applying its number format.
 *
 * This is a fallback for values Excel never formatted, such as a cell typed in
 * the grid a moment ago; a cell read from a file normally carries its own `w`.
 * Number formatting itself belongs to the calculation engine, not to the model.
 *
 * @param cell Cell to render.
 * @returns The text shown when no format applies.
 */
export function cellDisplayText(cell: CellModel | undefined): string {
  if (cell === undefined) return '';
  if (cell.w !== undefined) return cell.w;
  if (cell.v === undefined) return '';
  if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
  return String(cell.v);
}

/**
 * Extracts the numeric contribution of a cell to an aggregate.
 *
 * Excel aggregates ignore text, blanks, and error cells; date serials count as
 * their number.
 *
 * @param cell Cell to measure.
 * @returns The number, or `undefined` when the cell does not contribute.
 */
export function cellNumericValue(cell: CellModel | undefined): number | undefined {
  if (cell === undefined || cell.v === undefined) return undefined;
  if (typeof cell.v === 'number') return cell.v;
  return undefined;
}
