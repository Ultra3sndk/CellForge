/**
 * A1 address arithmetic for the worksheet grid.
 *
 * Addresses are stored 0-based internally (`CellRef`) and rendered as A1 text
 * for formulas, the name box, and the clipboard. Bounds are the ones Excel
 * enforces: 1 048 576 rows and 16 384 columns (XFD).
 */

/** Highest 0-based column index accepted by Excel (column `XFD`). */
export const MAX_COLUMN_INDEX = 16_383;

/** Highest 0-based row index accepted by Excel (row 1 048 576). */
export const MAX_ROW_INDEX = 1_048_575;

/** Number of rows in a worksheet. */
export const ROW_COUNT = MAX_ROW_INDEX + 1;

/** Number of columns in a worksheet. */
export const COLUMN_COUNT = MAX_COLUMN_INDEX + 1;

/** A canonical A1 cell key, for example `B7`. Always upper case, never absolute. */
export type CellKey = string;

/** A 0-based cell coordinate. */
export interface CellRef {
  row: number;
  col: number;
}

/** An inclusive rectangular range. `start` is the top-left corner. */
export interface CellRange {
  start: CellRef;
  end: CellRef;
}

const CELL_KEY_PATTERN = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})$/;
const COLUMN_NAME_PATTERN = /^[A-Za-z]{1,3}$/;

/**
 * Renders a 0-based column index as its Excel letters.
 *
 * @param index 0-based column index, from 0 (`A`) to 16 383 (`XFD`).
 * @returns The column letters in upper case.
 * @throws RangeError when the index is not an integer inside the sheet bounds.
 */
export function columnIndexToName(index: number): string {
  if (!Number.isInteger(index) || index < 0 || index > MAX_COLUMN_INDEX) {
    throw new RangeError(`Column index out of range: ${index}`);
  }
  let remaining = index + 1;
  let name = '';
  while (remaining > 0) {
    const digit = (remaining - 1) % 26;
    name = String.fromCharCode(65 + digit) + name;
    remaining = Math.floor((remaining - 1) / 26);
  }
  return name;
}

/**
 * Parses Excel column letters into a 0-based index.
 *
 * @param name Column letters, case insensitive.
 * @returns The 0-based index, or `undefined` when the name is not a valid column.
 */
export function columnNameToIndex(name: string): number | undefined {
  if (!COLUMN_NAME_PATTERN.test(name)) return undefined;
  const upper = name.toUpperCase();
  let index = 0;
  for (let position = 0; position < upper.length; position += 1) {
    index = index * 26 + (upper.charCodeAt(position) - 64);
  }
  const zeroBased = index - 1;
  return zeroBased <= MAX_COLUMN_INDEX ? zeroBased : undefined;
}

/**
 * Builds the canonical key of a cell reference.
 *
 * @param ref 0-based cell coordinate inside sheet bounds.
 * @returns The A1 key, for example `AB12`.
 * @throws RangeError when the reference is outside the sheet bounds.
 */
export function toCellKey(ref: CellRef): CellKey {
  const { row, col } = ref;
  if (!Number.isInteger(row) || row < 0 || row > MAX_ROW_INDEX) {
    throw new RangeError(`Row index out of range: ${row}`);
  }
  return `${columnIndexToName(col)}${row + 1}`;
}

/**
 * Parses an A1 cell address, with or without absolute markers.
 *
 * @param key Cell address such as `A1`, `$A$1`, or `c12`.
 * @returns The 0-based coordinate, or `undefined` when the text is not an address.
 */
export function parseCellKey(key: string): CellRef | undefined {
  const match = CELL_KEY_PATTERN.exec(key.trim());
  if (match === null) return undefined;
  const col = columnNameToIndex(match[1]!);
  if (col === undefined) return undefined;
  const row = Number.parseInt(match[2]!, 10) - 1;
  if (row < 0 || row > MAX_ROW_INDEX) return undefined;
  return { row, col };
}

/**
 * Parses a range expressed as `A1`, `A1:B7`, or `$A$1:$B$7`.
 *
 * @param text Range or single-cell address.
 * @returns The normalized inclusive range, or `undefined` when the text is invalid.
 */
export function parseRange(text: string): CellRange | undefined {
  const [first, second, ...rest] = text.split(':');
  if (first === undefined || rest.length > 0) return undefined;
  const start = parseCellKey(first);
  if (start === undefined) return undefined;
  if (second === undefined) return { start, end: { ...start } };
  const end = parseCellKey(second);
  if (end === undefined) return undefined;
  return normalizeRange({ start, end });
}

/**
 * Orders a range so that `start` is its top-left corner.
 *
 * @param range Possibly inverted range, as produced by a drag from bottom-right.
 * @returns A new range whose start precedes its end on both axes.
 */
export function normalizeRange(range: CellRange): CellRange {
  const { start, end } = range;
  return {
    start: { row: Math.min(start.row, end.row), col: Math.min(start.col, end.col) },
    end: { row: Math.max(start.row, end.row), col: Math.max(start.col, end.col) },
  };
}

/**
 * Tests whether a coordinate lies inside a range.
 *
 * @param range Range to test against; it is normalized first.
 * @param ref Coordinate to look up.
 * @returns `true` when the coordinate is inside the range, corners included.
 */
export function rangeContains(range: CellRange, ref: CellRef): boolean {
  const normalized = normalizeRange(range);
  return (
    ref.row >= normalized.start.row &&
    ref.row <= normalized.end.row &&
    ref.col >= normalized.start.col &&
    ref.col <= normalized.end.col
  );
}

/**
 * Counts the cells a range covers.
 *
 * @param range Range to measure; it is normalized first.
 * @returns Number of covered cells.
 */
export function rangeCellCount(range: CellRange): number {
  const normalized = normalizeRange(range);
  return (normalized.end.row - normalized.start.row + 1) * (normalized.end.col - normalized.start.col + 1);
}

/**
 * Visits every coordinate of a range in row-major order.
 *
 * Iteration stops as soon as the visitor returns `false`, which lets callers
 * abandon large ranges early.
 *
 * @param range Range to walk; it is normalized first.
 * @param visit Callback invoked with each coordinate; return `false` to stop.
 */
export function forEachCellInRange(range: CellRange, visit: (ref: CellRef) => boolean | void): void {
  const normalized = normalizeRange(range);
  for (let row = normalized.start.row; row <= normalized.end.row; row += 1) {
    for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
      if (visit({ row, col }) === false) return;
    }
  }
}

/**
 * Renders a range as A1 text.
 *
 * @param range Range to render.
 * @returns `A1` for a single cell, `A1:B7` otherwise.
 */
export function formatRangeA1(range: CellRange): string {
  const normalized = normalizeRange(range);
  const start = toCellKey(normalized.start);
  const end = toCellKey(normalized.end);
  return start === end ? start : `${start}:${end}`;
}

/**
 * Tells whether a worksheet name must be wrapped in single quotes in a formula.
 *
 * Beyond characters outside ASCII letters/digits/underscores/dots, Excel also
 * requires quotes when the name could be mistaken for a cell address (`A1`,
 * `Q1`, `FY2026`, `XFD1048576`), an R1C1 token (`R1C1`, `R`, `C`), or a
 * boolean literal (`TRUE`, `FALSE`).
 */
function needsSheetQuoting(name: string): boolean {
  if (!/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)) return true;
  const upper = name.toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE' || upper === 'R' || upper === 'C') return true;
  if (/^R(\d+)?C(\d+)?$/i.test(name)) return true;
  const a1 = /^([A-Za-z]{1,3})(\d+)$/.exec(name);
  if (a1 !== null) {
    const col = columnNameToIndex(a1[1]!);
    const row = Number(a1[2]!);
    if (col !== undefined && row >= 1 && row <= ROW_COUNT) return true;
  }
  return false;
}

/**
 * Quotes a sheet name for use inside a formula when required.
 *
 * Excel requires quotes around names containing anything but letters, digits,
 * and underscores, around names colliding with A1/R1C1/boolean tokens, and
 * doubles embedded apostrophes.
 *
 * @param name Worksheet name.
 * @returns The name, quoted when necessary.
 */
export function quoteSheetName(name: string): string {
  return needsSheetQuoting(name) ? `'${name.replace(/'/g, "''")}'` : name;
}

/**
 * Builds a cross-sheet reference such as `'Q1 2026'!B7`.
 *
 * @param sheetName Worksheet name.
 * @param key Cell key inside that worksheet.
 * @returns The qualified reference used in formula text.
 */
export function qualifyReference(sheetName: string, key: CellKey): string {
  return `${quoteSheetName(sheetName)}!${key}`;
}
