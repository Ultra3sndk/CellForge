/**
 * Values of the formula evaluator.
 *
 * A formula yields a scalar, an error, a rectangular array, or — for `LAMBDA`
 * only — a function. Blank is `null`: it is not `0` and not `""`, and the
 * comparison and conversion rules below are what tell it apart the way Excel does.
 */

import type { ErrorValue } from '@cellforge/model';

import type { Node } from './parser.js';

/** A single value, blank included. */
export type Scalar = number | string | boolean | null;

/** An error value travelling through a formula. */
export interface FormulaError {
  readonly kind: 'error';
  readonly code: ErrorValue;
}

/** A value an array cell can hold. */
export type Item = Scalar | FormulaError;

/** A rectangle of values, row by row. */
export interface ArrayValue {
  readonly kind: 'array';
  readonly rows: Item[][];
  /** `true` when produced by a single-cell reference (`A1`), to distinguish it from a dynamic array result. */
  readonly singleRef?: true;
}

/** A function value built by `LAMBDA`, closed over the names visible where it was made. */
export interface LambdaValue {
  readonly kind: 'lambda';
  readonly params: readonly string[];
  readonly body: Node;
  readonly scope: ReadonlyMap<string, Value>;
  readonly omitted?: ReadonlySet<string>;
}

/** Anything a formula can evaluate to. */
export type Value = Item | ArrayValue | LambdaValue;

/** Most cells an array may hold: Excel's own sheet is 17 billion, memory is not. */
export const MAX_ARRAY_CELLS = 2_000_000;

/**
 * Builds an error value.
 *
 * @param code Error code.
 * @returns The error.
 */
export function error(code: ErrorValue): FormulaError {
  return { kind: 'error', code };
}

/**
 * @param value Value to test.
 * @returns Whether it is an error value.
 */
export function isError(value: unknown): value is FormulaError {
  return typeof value === 'object' && value !== null && (value as { kind?: unknown }).kind === 'error';
}

/**
 * @param value Value to test.
 * @returns Whether it is an array.
 */
export function isArray(value: unknown): value is ArrayValue {
  return typeof value === 'object' && value !== null && (value as { kind?: unknown }).kind === 'array';
}

/**
 * @param value Value to test.
 * @returns Whether it is a lambda.
 */
export function isLambda(value: unknown): value is LambdaValue {
  return typeof value === 'object' && value !== null && (value as { kind?: unknown }).kind === 'lambda';
}

/**
 * @param value Value to test.
 * @returns Whether it is a multi-cell array (more than 1x1).
 */
export function isMultiCellArray(value: Value): value is ArrayValue {
  return isArray(value) && (value.rows.length > 1 || (value.rows[0]?.length ?? 0) > 1);
}

/**
 * Builds an array value from rectangular rows.
 *
 * Keeps 1x1 arrays wrapped so aggregates can distinguish array/reference origins
 * from direct scalar literals.
 *
 * @param rows Rows of the array; all of the same length.
 * @returns The array value.
 */
export function arrayOf(rows: Item[][]): Value {
  return { kind: 'array', rows };
}

/**
 * Views a value as rows.
 *
 * @param value Scalar, error or array.
 * @returns Its rows: a scalar is a 1x1 array.
 */
export function toRows(value: Value): Item[][] {
  if (isArray(value)) return value.rows;
  if (isLambda(value)) return [[error('#CALC!')]];
  return [[value]];
}

/**
 * @param rows Rows of an array.
 * @returns Number of columns, `0` for none.
 */
export function widthOf(rows: readonly (readonly Item[])[]): number {
  return rows[0]?.length ?? 0;
}

/**
 * Computes the combined dimensions of one or more rectangles under 2D broadcasting.
 *
 * @param shapes Rectangles to combine.
 * @returns Broadcast height and width.
 */
export function broadcastShape(shapes: readonly (readonly (readonly Item[])[])[]): { height: number; width: number } {
  let height = 1;
  let width = 1;
  for (const shape of shapes) {
    if (shape.length > height) height = shape.length;
    const w = widthOf(shape);
    if (w > width) width = w;
  }
  return { height, width };
}

const NUMERIC_TEXT = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;

/**
 * Converts an item to a number the way arithmetic does.
 *
 * @param item Item to convert.
 * @returns The number, or the error that stops a calculation.
 */
export function toNumber(item: Item): number | FormulaError {
  if (isError(item)) return item;
  if (item === null) return 0;
  if (typeof item === 'number') return Number.isFinite(item) ? (item === 0 ? 0 : item) : error('#NUM!');
  if (typeof item === 'boolean') return item ? 1 : 0;
  const text = item.trim();
  if (text === '') return error('#VALUE!');
  const percent = text.endsWith('%');
  const body = percent ? text.slice(0, -1).trimEnd() : text;
  if (!NUMERIC_TEXT.test(body)) return error('#VALUE!');
  const parsed = Number(body);
  const result = percent ? parsed / 100 : parsed;
  if (!Number.isFinite(result)) return error('#VALUE!');
  return result === 0 ? 0 : result;
}

/**
 * Converts an item to text the way `&` does.
 *
 * @param item Item to convert.
 * @returns The text, or the error that stops a calculation.
 */
export function toText(item: Item): string | FormulaError {
  if (isError(item)) return item;
  if (item === null) return '';
  if (typeof item === 'boolean') return item ? 'TRUE' : 'FALSE';
  if (typeof item === 'number') return formatNumber(item);
  return item;
}

/**
 * Converts an item to a boolean the way `IF` does.
 *
 * @param item Item to convert.
 * @returns The boolean, or the error that stops a calculation.
 */
export function toBoolean(item: Item): boolean | FormulaError {
  if (isError(item)) return item;
  if (item === null) return false;
  if (typeof item === 'boolean') return item;
  if (typeof item === 'number') return item !== 0;
  const upper = item.toUpperCase();
  if (upper === 'TRUE') return true;
  if (upper === 'FALSE') return false;
  return error('#VALUE!');
}

/**
 * Renders a number with the 15 significant digits a sheet keeps.
 *
 * @param value Number to render.
 * @returns Its text.
 */
export function formatNumber(value: number): string {
  const normalized = value === 0 ? 0 : value;
  if (Number.isInteger(normalized)) return String(normalized);
  return String(Number(normalized.toPrecision(15)));
}

/** Deterministic, locale-independent collator so accents sort near their base letters without host-locale drift. */
const TEXT_COLLATOR = new Intl.Collator('en', { sensitivity: 'accent' });

/** Position of a kind of value in a sort: numbers, then text, then logicals, then errors, then blanks. */
function rank(item: Item): number {
  if (typeof item === 'number') return 0;
  if (typeof item === 'string') return 1;
  if (typeof item === 'boolean') return 2;
  if (isError(item)) return 3;
  return 4;
}

/**
 * Orders two items the way Excel's sort does.
 *
 * Numbers come before text, text before logicals, then errors, then blanks;
 * text compares without regard to case, deterministically across locales.
 *
 * @param left First item.
 * @param right Second item.
 * @returns Negative, zero or positive.
 */
export function compareItems(left: Item, right: Item): number {
  const byKind = rank(left) - rank(right);
  if (byKind !== 0) return byKind;
  if (typeof left === 'number' && typeof right === 'number') return left - right;
  if (typeof left === 'string' && typeof right === 'string') {
    const cmp = TEXT_COLLATOR.compare(left, right);
    if (cmp !== 0) return cmp;
    const a = left.toLowerCase();
    const b = right.toLowerCase();
    return a < b ? -1 : a > b ? 1 : 0;
  }
  if (typeof left === 'boolean' && typeof right === 'boolean') return Number(left) - Number(right);
  if (isError(left) && isError(right)) return left.code < right.code ? -1 : left.code > right.code ? 1 : 0;
  return 0;
}

/**
 * Compares two items the way `=` does.
 *
 * Blank equals `0` and `""`, text ignores case, and a number never equals the
 * text that spells it.
 *
 * @param left First item.
 * @param right Second item.
 * @returns Whether they are equal.
 */
export function equalItems(left: Item, right: Item): boolean {
  const a = left === null ? (typeof right === 'string' ? '' : typeof right === 'boolean' ? false : 0) : left;
  const b = right === null ? (typeof left === 'string' ? '' : typeof left === 'boolean' ? false : 0) : right;
  return rank(a) === rank(b) && compareItems(a, b) === 0;
}

/**
 * Applies a function to every item of a value.
 *
 * @param value Scalar or array.
 * @param transform Function of one item.
 * @returns A scalar for a scalar or 1x1 array, an array otherwise.
 */
export function mapValue(value: Value, transform: (item: Item) => Item): Value {
  if (isLambda(value)) return error('#CALC!');
  if (!isMultiCellArray(value)) {
    return transform(isArray(value) ? (value.rows[0]?.[0] ?? null) : value);
  }
  return { kind: 'array', rows: value.rows.map((row) => row.map(transform)) };
}

/**
 * Combines two values item by item, repeating a single row or column across the other.
 *
 * Where the shapes cannot be matched the cell is `#N/A`, as in Excel.
 *
 * @param left First value.
 * @param right Second value.
 * @param combine Function of one item from each.
 * @returns A scalar when neither side is a multi-cell array, an array otherwise.
 */
export function zipValues(left: Value, right: Value, combine: (a: Item, b: Item) => Item): Value {
  if (isLambda(left) || isLambda(right)) return error('#CALC!');
  if (!isMultiCellArray(left) && !isMultiCellArray(right)) {
    const a = isArray(left) ? (left.rows[0]?.[0] ?? null) : left;
    const b = isArray(right) ? (right.rows[0]?.[0] ?? null) : right;
    return combine(a, b);
  }
  const a = toRows(left);
  const b = toRows(right);
  const widthA = a[0]?.length ?? 0;
  const widthB = b[0]?.length ?? 0;
  const height = a.length === 1 ? b.length : b.length === 1 ? a.length : Math.max(a.length, b.length);
  const width = widthA === 1 ? widthB : widthB === 1 ? widthA : Math.max(widthA, widthB);
  if (height * width > MAX_ARRAY_CELLS) return error('#NUM!');
  const rows: Item[][] = [];
  for (let r = 0; r < height; r += 1) {
    const row: Item[] = [];
    for (let c = 0; c < width; c += 1) {
      const x = itemAt(a, r, c);
      const y = itemAt(b, r, c);
      row.push(x === undefined || y === undefined ? error('#N/A') : combine(x, y));
    }
    rows.push(row);
  }
  return { kind: 'array', rows };
}

/**
 * Reads an item of a rectangle, a single row or column standing for all of its kind.
 *
 * @param rows Rectangle to read.
 * @param row Row index.
 * @param col Column index.
 * @returns The item, or `undefined` outside the rectangle.
 */
export function itemAt(rows: readonly (readonly Item[])[], row: number, col: number): Item | undefined {
  const r = rows.length === 1 ? 0 : row;
  const c = (rows[0]?.length ?? 0) === 1 ? 0 : col;
  return rows[r]?.[c];
}

