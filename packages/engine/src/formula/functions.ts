/**
 * The functions of the evaluator.
 *
 * The dynamic array family — `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`,
 * `XLOOKUP` — and the lambda helpers (`MAP`, `REDUCE`, `SCAN`, `BYROW`, `BYCOL`,
 * `MAKEARRAY`) are the point; the scalar functions are the ones a formula needs
 * to be written around them. Every function is eager: `LET`, `LAMBDA` and the
 * conditionals are handled by the evaluator, which sees the unevaluated tree.
 *
 * An argument that was left out arrives as `undefined`, which is how a function
 * tells `SORT(a, , -1)` from `SORT(a, 1, -1)`.
 */

import { registerExtraFunctions } from './functions-extra.js';
import { registerPalier4Functions } from './functions-palier4.js';
import {
  MAX_ARRAY_CELLS,
  arrayOf,
  broadcastShape,
  compareItems,
  equalItems,
  error,
  isArray,
  isError,
  isLambda,
  isMultiCellArray,
  itemAt,
  mapValue,
  toBoolean,
  toNumber,
  toRows,
  toText,
  widthOf,
  zipValues,
  type FormulaError,
  type Item,
  type LambdaValue,
  type Value,
} from './values.js';

/** What a function can ask of the evaluator. */
export interface FunctionContext {
  /** Calls a lambda with arguments. */
  apply(lambda: LambdaValue, args: readonly (Value | undefined)[]): Value;
  /** Whether the formula has exhausted its evaluation step budget. */
  exhausted(): boolean;
}

/** A function of the evaluator. */
export type SheetFunction = (args: readonly (Value | undefined)[], context: FunctionContext) => Value;

type Args = readonly (Value | undefined)[];

/** Internal registry of every function by upper-case name. */
const registry = new Map<string, SheetFunction>();

/**
 * Looks up a built-in function by its upper-case name.
 *
 * @param name Upper-case function name.
 * @returns The implementation, or `undefined` when unknown.
 */
export function getFunction(name: string): SheetFunction | undefined {
  return registry.get(name);
}

export function registerFunction(name: string, implementation: SheetFunction): void {
  registry.set(name, implementation);
}

function register(name: string, implementation: SheetFunction): void {
  registry.set(name, implementation);
}

function finite(value: number): number | FormulaError {
  return Number.isFinite(value) ? (value === 0 ? 0 : value) : error('#NUM!');
}

// ---------------------------------------------------------------------------
// Argument helpers
// ---------------------------------------------------------------------------

/** The one item an argument stands for, or the error that says it cannot. */
function scalar(value: Value | undefined): Item | FormulaError | undefined {
  if (value === undefined) return undefined;
  if (isLambda(value)) return error('#CALC!');
  if (isArray(value)) {
    return value.rows.length === 1 && value.rows[0]?.length === 1 ? (value.rows[0][0] ?? null) : error('#VALUE!');
  }
  return value;
}

/** An integer argument: the default when it was left out, the error when it is not a number. */
function integer(value: Value | undefined, fallback: number): number | FormulaError {
  const item = scalar(value);
  if (item === undefined) return fallback;
  const number = toNumber(item);
  return isError(number) ? number : Math.trunc(number);
}

/** A logical argument: the default when it was left out. */
function flag(value: Value | undefined, fallback: boolean): boolean | FormulaError {
  const item = scalar(value);
  if (item === undefined) return fallback;
  return toBoolean(item);
}

/** Every item of a value, row by row. */
function items(value: Value): Item[] {
  const rows = toRows(value);
  const flat: Item[] = [];
  for (const row of rows) {
    for (const item of row) flat.push(item);
  }
  return flat;
}

function transpose(rows: readonly (readonly Item[])[]): Item[][] {
  const width = widthOf(rows);
  return Array.from({ length: width }, (_, c) => rows.map((row) => row[c] ?? error('#N/A')));
}

function lambdaOf(value: Value | undefined): LambdaValue | FormulaError {
  return isLambda(value) ? value : error('#VALUE!');
}

/** What a lambda used as a cell function must give back: a single value. */
function singleOf(value: Value): Item {
  if (isLambda(value)) return error('#CALC!');
  if (isArray(value)) {
    if (value.rows.length === 1 && value.rows[0]?.length === 1) return value.rows[0][0] ?? null;
    return error('#CALC!');
  }
  return value;
}

// ---------------------------------------------------------------------------
// Scalar and aggregate functions
// ---------------------------------------------------------------------------

/**
 * Collects the numbers an aggregate works on.
 *
 * Inside a range or array only numbers count — text, logicals and blanks are skipped —
 * while an argument written directly as a literal is converted. An error stops everything.
 */
function collectNumbers(args: Args): number[] | FormulaError {
  const numbers: number[] = [];
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isLambda(arg)) return error('#CALC!');
    if (isArray(arg)) {
      for (const row of arg.rows) {
        for (const item of row) {
          if (isError(item)) return item;
          if (typeof item === 'number') {
            if (!Number.isFinite(item)) return error('#NUM!');
            numbers.push(item);
          }
        }
      }
      continue;
    }
    const number = toNumber(arg);
    if (isError(number)) return number;
    numbers.push(number);
  }
  return numbers;
}

register('TRUE', (args) => (args.length === 0 ? true : error('#VALUE!')));
register('FALSE', (args) => (args.length === 0 ? false : error('#VALUE!')));
register('SINGLE', ([value]) => {
  if (value === undefined) return error('#VALUE!');
  if (isLambda(value)) return error('#CALC!');
  return isArray(value) ? (value.rows[0]?.[0] ?? null) : value;
});

register('SUM', (args) => {
  const numbers = collectNumbers(args);
  if (isError(numbers)) return numbers;
  let total = 0;
  for (let i = 0; i < numbers.length; i += 1) total += numbers[i]!;
  return finite(total);
});
register('SUMPRODUCT', (args) => {
  // Arrays of one shape multiplied cell by cell and added; anything that is not a number counts as zero.
  const shapes = args.map((arg) => (arg === undefined || isLambda(arg) ? undefined : toRows(arg)));
  if (shapes.length === 0 || shapes.some((rows) => rows === undefined)) return error('#VALUE!');
  const first = shapes[0]!;
  const width = widthOf(first);
  if (shapes.some((rows) => rows!.length !== first.length || widthOf(rows!) !== width)) return error('#VALUE!');
  let total = 0;
  for (let row = 0; row < first.length; row += 1) {
    for (let column = 0; column < width; column += 1) {
      let product = 1;
      for (const rows of shapes) {
        const item = rows![row]![column];
        if (isError(item)) return item;
        product *= typeof item === 'number' ? item : 0;
      }
      total += product;
    }
  }
  return finite(total);
});
register('AVERAGE', (args) => {
  const numbers = collectNumbers(args);
  if (isError(numbers)) return numbers;
  if (numbers.length === 0) return error('#DIV/0!');
  let total = 0;
  for (let i = 0; i < numbers.length; i += 1) total += numbers[i]!;
  return finite(total / numbers.length);
});
register('MIN', (args) => {
  const numbers = collectNumbers(args);
  if (isError(numbers)) return numbers;
  if (numbers.length === 0) return 0;
  let best = numbers[0]!;
  for (let i = 1; i < numbers.length; i += 1) {
    if (numbers[i]! < best) best = numbers[i]!;
  }
  return best === 0 ? 0 : best;
});
register('MAX', (args) => {
  const numbers = collectNumbers(args);
  if (isError(numbers)) return numbers;
  if (numbers.length === 0) return 0;
  let best = numbers[0]!;
  for (let i = 1; i < numbers.length; i += 1) {
    if (numbers[i]! > best) best = numbers[i]!;
  }
  return best === 0 ? 0 : best;
});
register('COUNT', (args) => {
  let count = 0;
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isArray(arg)) {
      for (const row of arg.rows) {
        for (const item of row) {
          if (typeof item === 'number') count += 1;
        }
      }
    } else if (!isLambda(arg) && !isError(arg) && !isError(toNumber(arg)) && arg !== null) {
      count += 1;
    }
  }
  return count;
});
register('COUNTA', (args) => {
  let count = 0;
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isArray(arg)) {
      for (const row of arg.rows) {
        for (const item of row) {
          if (item !== null) count += 1;
        }
      }
    } else if (arg !== null) {
      count += 1;
    }
  }
  return count;
});

register('SUBTOTAL', (args) => {
  if (args.length < 2) return error('#VALUE!');
  const codeItem = scalar(args[0]);
  if (codeItem === undefined) return error('#VALUE!');
  if (isError(codeItem)) return codeItem;
  const codeNum = toNumber(codeItem);
  if (isError(codeNum)) return error('#VALUE!');
  const rawCode = Math.trunc(codeNum);
  const code = rawCode >= 101 && rawCode <= 111 ? rawCode - 100 : rawCode;
  if (code < 1 || code > 11) return error('#VALUE!');
  const rest = args.slice(1);
  if (code === 2) return getFunction('COUNT')!(rest, { apply: () => error('#CALC!'), exhausted: () => false });
  if (code === 3) return getFunction('COUNTA')!(rest, { apply: () => error('#CALC!'), exhausted: () => false });
  const numbers = collectNumbers(rest);
  if (isError(numbers)) return numbers;
  switch (code) {
    case 1: {
      if (numbers.length === 0) return error('#DIV/0!');
      let total = 0;
      for (let i = 0; i < numbers.length; i += 1) total += numbers[i]!;
      return finite(total / numbers.length);
    }
    case 4:
      return numbers.length === 0 ? 0 : Math.max(...numbers);
    case 5:
      return numbers.length === 0 ? 0 : Math.min(...numbers);
    case 6: {
      if (numbers.length === 0) return 0;
      let product = 1;
      for (let i = 0; i < numbers.length; i += 1) product *= numbers[i]!;
      return finite(product);
    }
    case 7:
    case 10: {
      if (numbers.length < 2) return error('#DIV/0!');
      let mean = 0;
      for (let i = 0; i < numbers.length; i += 1) mean += numbers[i]!;
      mean /= numbers.length;
      let sumSq = 0;
      for (let i = 0; i < numbers.length; i += 1) {
        const diff = numbers[i]! - mean;
        sumSq += diff * diff;
      }
      const variance = sumSq / (numbers.length - 1);
      return finite(code === 7 ? Math.sqrt(variance) : variance);
    }
    case 8:
    case 11: {
      if (numbers.length === 0) return error('#DIV/0!');
      let mean = 0;
      for (let i = 0; i < numbers.length; i += 1) mean += numbers[i]!;
      mean /= numbers.length;
      let sumSq = 0;
      for (let i = 0; i < numbers.length; i += 1) {
        const diff = numbers[i]! - mean;
        sumSq += diff * diff;
      }
      const variance = sumSq / numbers.length;
      return finite(code === 8 ? Math.sqrt(variance) : variance);
    }
    case 9: {
      let total = 0;
      for (let i = 0; i < numbers.length; i += 1) total += numbers[i]!;
      return finite(total);
    }
    default:
      return error('#VALUE!');
  }
});

function logical(args: Args, combine: (values: boolean[]) => boolean): Value {
  const values: boolean[] = [];
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isLambda(arg)) return error('#CALC!');
    if (isArray(arg)) {
      for (const row of arg.rows) {
        for (const item of row) {
          if (isError(item)) return item;
          if (typeof item === 'boolean') values.push(item);
          else if (typeof item === 'number') values.push(item !== 0);
        }
      }
      continue;
    }
    const truth = toBoolean(arg);
    if (isError(truth)) return truth;
    values.push(truth);
  }
  return values.length === 0 ? error('#VALUE!') : combine(values);
}
register('AND', (args) => logical(args, (values) => values.every(Boolean)));
register('OR', (args) => logical(args, (values) => values.some(Boolean)));

function lift1(name: string, transform: (item: Item) => Item): void {
  register(name, ([value]) => (value === undefined ? error('#VALUE!') : mapValue(value, transform)));
}
function lift2(name: string, combine: (a: Item, b: Item) => Item, fallback?: Item): void {
  register(name, ([left, right]) => {
    if (left === undefined) return error('#VALUE!');
    if (right === undefined && fallback === undefined) return error('#VALUE!');
    return zipValues(left, right ?? (fallback as Item), combine);
  });
}
function numeric1(name: string, transform: (n: number) => number | FormulaError): void {
  lift1(name, (item) => {
    const number = toNumber(item);
    return isError(number) ? number : transform(number);
  });
}
function numeric2(name: string, combine: (a: number, b: number) => number | FormulaError, fallback?: number): void {
  lift2(
    name,
    (a, b) => {
      const x = toNumber(a);
      if (isError(x)) return x;
      const y = toNumber(b);
      return isError(y) ? y : combine(x, y);
    },
    fallback,
  );
}
function text1(name: string, transform: (text: string) => Item): void {
  lift1(name, (item) => {
    const text = toText(item);
    return isError(text) ? text : transform(text);
  });
}

numeric1('ABS', (n) => finite(Math.abs(n)));
numeric1('INT', (n) => finite(Math.floor(n)));
numeric1('SQRT', (n) => (n < 0 ? error('#NUM!') : finite(Math.sqrt(n))));
numeric2('MOD', (a, b) => {
  if (b === 0) return error('#DIV/0!');
  const quotient = a / b;
  if (!Number.isFinite(quotient)) return error('#NUM!');
  return finite(a - b * Math.floor(quotient));
});
numeric2('POWER', (a, b) => {
  if (a === 0 && b === 0) return error('#NUM!');
  if (a === 0 && b < 0) return error('#DIV/0!');
  return finite(a ** b);
});
numeric2(
  'ROUND',
  (n, digits) => {
    if (n === 0) return 0;
    const d = Math.trunc(digits);
    if (d < -308) return 0;
    if (d > 324) return n;
    if (d >= 0) {
      if (Math.abs(n) >= 1e16) return n;
      if (d <= 308) {
        const factor = 10 ** d;
        const scaled = Math.abs(n) * factor;
        if (!Number.isFinite(scaled) || scaled >= 1e16) return n;
        // Half away from zero, as a sheet rounds, with the tiny excess that binary fractions carry removed.
        const rounded = Math.round(Number((scaled + Number.EPSILON * scaled).toPrecision(15)));
        return finite((Math.sign(n) * rounded) / factor);
      }
      const scale1 = 1e300;
      const scale2 = 10 ** (d - 300);
      const scaled = Math.abs(n) * scale1 * scale2;
      if (!Number.isFinite(scaled) || scaled >= 1e16) return n;
      const rounded = Math.round(Number((scaled + Number.EPSILON * scaled).toPrecision(15)));
      return finite((Math.sign(n) * rounded) / scale2 / scale1);
    }
    const divisor = 10 ** -d;
    const scaled = Math.abs(n) / divisor;
    const rounded = Math.round(Number((scaled + Number.EPSILON * scaled).toPrecision(15)));
    return finite(Math.sign(n) * rounded * divisor);
  },
  0,
);
text1('LEN', (text) => text.length);
text1('UPPER', (text) => text.toUpperCase());
text1('LOWER', (text) => text.toLowerCase());
text1('TRIM', (text) => text.replace(/^ +| +$/g, '').replace(/ {2,}/g, ' '));
lift1('NOT', (item) => {
  const truth = toBoolean(item);
  return isError(truth) ? truth : !truth;
});
lift1('ISNUMBER', (item) => typeof item === 'number');
lift1('ISTEXT', (item) => typeof item === 'string');
lift1('ISBLANK', (item) => item === null);
lift1('ISERROR', (item) => isError(item));
lift1('ISNA', (item) => isError(item) && item.code === '#N/A');

function joined(values: readonly Item[]): Item {
  let output = '';
  for (const value of values) {
    const text = toText(value);
    if (isError(text)) return text;
    output += text;
  }
  return output;
}
register('CONCAT', (args) => joined(args.flatMap((arg) => (arg === undefined ? [] : items(arg)))));
register('CONCATENATE', (args) => joined(args.map((arg) => scalar(arg) ?? null)));

// ---------------------------------------------------------------------------
// Shape
// ---------------------------------------------------------------------------

register('ROWS', ([value]) => {
  if (value === undefined) return error('#VALUE!');
  if (isLambda(value)) return error('#CALC!');
  return isError(value) ? value : toRows(value).length;
});
register('COLUMNS', ([value]) => {
  if (value === undefined) return error('#VALUE!');
  if (isLambda(value)) return error('#CALC!');
  return isError(value) ? value : widthOf(toRows(value));
});
register('TRANSPOSE', ([value]) => (value === undefined ? error('#VALUE!') : arrayOf(transpose(toRows(value)))));

register('INDEX', ([array, rowArg, colArg]) => {
  if (array === undefined) return error('#VALUE!');
  if (isLambda(array)) return error('#CALC!');
  const rows = toRows(array);
  const rowCount = rows.length;
  const colCount = widthOf(rows);
  // A one-row array takes its single index as a column, which is how `INDEX({1,2,3}, 2)` reads.
  const singleRow = rowCount === 1 && colArg === undefined && colCount > 1;

  const hasArrayIndex = (rowArg !== undefined && isMultiCellArray(rowArg)) || (colArg !== undefined && isMultiCellArray(colArg));
  if (hasArrayIndex) {
    const rRows: Item[][] = singleRow ? [[1]] : rowArg === undefined ? [[1]] : toRows(rowArg);
    const cRows: Item[][] = singleRow ? toRows(rowArg!) : colArg === undefined ? [[1]] : toRows(colArg);
    const { height, width } = broadcastShape([rRows, cRows]);
    if (height * width > MAX_ARRAY_CELLS) return error('#NUM!');
    const result: Item[][] = [];
    for (let ri = 0; ri < height; ri += 1) {
      const line: Item[] = [];
      for (let ci = 0; ci < width; ci += 1) {
        const rItem = itemAt(rRows, ri, ci);
        const cItem = itemAt(cRows, ri, ci);
        if (rItem === undefined || cItem === undefined) {
          line.push(error('#N/A'));
          continue;
        }
        const rNum = toNumber(rItem);
        if (isError(rNum)) {
          line.push(rNum);
          continue;
        }
        const cNum = toNumber(cItem);
        if (isError(cNum)) {
          line.push(cNum);
          continue;
        }
        let r = Math.trunc(rNum);
        let c = Math.trunc(cNum);
        if (r < 0 || c < 0) {
          line.push(error('#VALUE!'));
          continue;
        }
        if (r === 0) {
          if (rowCount === 1) r = 1;
          else {
            line.push(error('#VALUE!'));
            continue;
          }
        }
        if (c === 0) {
          if (colCount === 1) c = 1;
          else {
            line.push(error('#VALUE!'));
            continue;
          }
        }
        if (r > rowCount || c > colCount) {
          line.push(error('#REF!'));
          continue;
        }
        line.push(rows[r - 1]?.[c - 1] ?? error('#REF!'));
      }
      result.push(line);
    }
    return arrayOf(result);
  }

  const row = integer(rowArg, 0);
  if (isError(row)) return row;
  const col = integer(singleRow ? rowArg : colArg, 0);
  if (isError(col)) return col;
  const r = singleRow ? 0 : row;
  if (r < 0 || col < 0) return error('#VALUE!');
  if (r > rowCount || col > colCount) return error('#REF!');
  if (r === 0 && col === 0) return arrayOf(rows.map((line) => [...line]));
  if (r === 0) return arrayOf(rows.map((line) => [line[col - 1] ?? error('#REF!')]));
  if (col === 0) return arrayOf([[...(rows[r - 1] ?? [])]]);
  return arrayOf([[rows[r - 1]?.[col - 1] ?? error('#REF!')]]);
});

function stack(args: Args, vertical: boolean): Value {
  if (args.length === 0) return error('#VALUE!');
  const parts: Item[][][] = [];
  for (const arg of args) {
    if (arg === undefined) return error('#VALUE!');
    if (isLambda(arg)) return error('#CALC!');
    parts.push(toRows(arg));
  }
  if (vertical) {
    let width = 0;
    let totalRows = 0;
    for (const part of parts) {
      const w = widthOf(part);
      if (w > width) width = w;
      totalRows += part.length;
    }
    if (width * totalRows > MAX_ARRAY_CELLS) return error('#NUM!');
    const rows: Item[][] = [];
    for (const part of parts) {
      for (const row of part) {
        rows.push(Array.from({ length: width }, (_, c) => row[c] ?? error('#N/A')));
      }
    }
    return arrayOf(rows);
  }
  let height = 0;
  let totalCols = 0;
  for (const part of parts) {
    if (part.length > height) height = part.length;
    totalCols += widthOf(part);
  }
  if (height * totalCols > MAX_ARRAY_CELLS) return error('#NUM!');
  return arrayOf(
    Array.from({ length: height }, (_, r) => {
      const line: Item[] = [];
      for (const part of parts) {
        const w = widthOf(part);
        for (let c = 0; c < w; c += 1) line.push(part[r]?.[c] ?? error('#N/A'));
      }
      return line;
    }),
  );
}
register('VSTACK', (args) => stack(args, true));
register('HSTACK', (args) => stack(args, false));

// ---------------------------------------------------------------------------
// Dynamic arrays
// ---------------------------------------------------------------------------

register('SEQUENCE', ([rowsArg, colsArg, startArg, stepArg]) => {
  const rows = integer(rowsArg, 1);
  const cols = integer(colsArg, 1);
  if (isError(rows)) return rows;
  if (isError(cols)) return cols;
  const startItem = scalar(startArg);
  const stepItem = scalar(stepArg);
  const start = startItem === undefined ? 1 : toNumber(startItem);
  const step = stepItem === undefined ? 1 : toNumber(stepItem);
  if (isError(start)) return start;
  if (isError(step)) return step;
  if (rows < 1 || cols < 1) return error('#CALC!');
  if (rows * cols > MAX_ARRAY_CELLS) return error('#NUM!');
  return arrayOf(
    Array.from({ length: rows }, (_, r) =>
      Array.from({ length: cols }, (_, c) => finite(start + (r * cols + c) * step)),
    ),
  );
});

/** Whether an `include` cell keeps its row, column or record. */
function keeps(item: Item): boolean | FormulaError {
  if (isError(item)) return item;
  if (item === null) return false;
  if (typeof item === 'boolean') return item;
  if (typeof item === 'number') return item !== 0;
  return error('#VALUE!');
}

register('FILTER', ([array, include, ifEmpty]) => {
  if (array === undefined || include === undefined) return error('#VALUE!');
  const rows = toRows(array);
  const marks = toRows(include);
  const byRow = widthOf(marks) === 1 && marks.length === rows.length;
  const byColumn = marks.length === 1 && widthOf(marks) === widthOf(rows);
  if (!byRow && !byColumn) return error('#VALUE!');

  const verdicts = items(include).map(keeps);
  const failed = verdicts.find(isError);
  if (failed !== undefined) return failed;

  const kept = (index: number): boolean => verdicts[index] === true;
  const result = byRow
    ? rows.filter((_, index) => kept(index))
    : rows.map((row) => row.filter((_, index) => kept(index)));
  if (result.length === 0 || widthOf(result) === 0) return ifEmpty === undefined ? error('#CALC!') : ifEmpty;
  return arrayOf(result.map((row) => [...row]));
});

/** Orders two items for a sort: blanks last in either direction, the rest as Excel does. */
function byKey(a: Item, b: Item, descending: boolean): number {
  if (a === null && b === null) return 0;
  if (a === null) return 1;
  if (b === null) return -1;
  const order = compareItems(a, b);
  return descending ? -order : order;
}

/** Sorts records — rows, or the columns when `byCol` — by keys that say how. */
function sortRecords(records: Item[][], keys: readonly (readonly Item[])[], descending: readonly boolean[]): Item[][] {
  const order = records.map((_, index) => index);
  order.sort((x, y) => {
    for (let k = 0; k < keys.length; k += 1) {
      const result = byKey(keys[k]?.[x] ?? null, keys[k]?.[y] ?? null, descending[k] ?? false);
      if (result !== 0) return result;
    }
    return x - y;
  });
  return order.map((index) => records[index] ?? []);
}

register('SORT', ([array, indexArg, orderArg, byColArg]) => {
  if (array === undefined) return error('#VALUE!');
  const byCol = flag(byColArg, false);
  if (isError(byCol)) return byCol;
  const rows = toRows(array);
  const records = byCol ? transpose(rows) : rows;
  const fields = widthOf(records);

  const indexes = (indexArg === undefined ? [1] : items(indexArg)).map(toNumber);
  const orders = (orderArg === undefined ? [1] : items(orderArg)).map(toNumber);
  const bad = [...indexes, ...orders].find(isError);
  if (bad !== undefined) return bad;
  const columns = indexes as number[];
  const directions = orders as number[];
  if (directions.length !== 1 && directions.length !== columns.length) return error('#VALUE!');
  if (columns.some((index) => !Number.isInteger(index) || index < 1 || index > fields)) return error('#VALUE!');
  if (directions.some((order) => order !== 1 && order !== -1)) return error('#VALUE!');

  const keys = columns.map((index) => records.map((record) => record[index - 1] ?? null));
  const descending = columns.map((_, k) => (directions.length === 1 ? directions[0] : directions[k]) === -1);
  const sorted = sortRecords(records, keys, descending);
  return arrayOf(byCol ? transpose(sorted) : sorted.map((row) => [...row]));
});

register('SORTBY', (args) => {
  const [array, ...rest] = args;
  if (array === undefined || rest.length === 0) return error('#VALUE!');
  const rows = toRows(array);

  const by: Item[][] = [];
  const descending: boolean[] = [];
  let vertical: boolean | undefined;
  for (let at = 0; at < rest.length; at += 2) {
    const keyArg = rest[at];
    if (keyArg === undefined) return error('#VALUE!');
    const key = toRows(keyArg);
    const column = widthOf(key) === 1 && key.length === rows.length;
    const row = key.length === 1 && widthOf(key) === widthOf(rows);
    if (!column && !row) return error('#VALUE!');
    if (vertical !== undefined && vertical !== column) return error('#VALUE!');
    vertical = column;
    by.push(items(keyArg));
    const order = integer(rest[at + 1], 1);
    if (isError(order)) return order;
    if (order !== 1 && order !== -1) return error('#VALUE!');
    descending.push(order === -1);
  }
  const records = vertical ? rows : transpose(rows);
  const sorted = sortRecords(records, by, descending);
  return arrayOf(vertical ? sorted.map((row) => [...row]) : transpose(sorted));
});

/** A comparable spelling of an item, so records can be counted without delimiter collisions. */
function identity(item: Item): string {
  if (item === null) return 'z';
  if (isError(item)) return `e:${item.code}`;
  if (typeof item === 'number') return `n:${item === 0 ? 0 : item}`;
  if (typeof item === 'boolean') return `b:${item}`;
  return `s:${item.toLowerCase()}`;
}

register('UNIQUE', ([array, byColArg, onceArg]) => {
  if (array === undefined) return error('#VALUE!');
  const byCol = flag(byColArg, false);
  const once = flag(onceArg, false);
  if (isError(byCol)) return byCol;
  if (isError(once)) return once;

  const rows = toRows(array);
  const records = byCol ? transpose(rows) : rows;
  const seen = new Map<string, { record: Item[]; count: number }>();
  for (const record of records) {
    const key = JSON.stringify(record.map(identity));
    const known = seen.get(key);
    if (known === undefined) seen.set(key, { record, count: 1 });
    else known.count += 1;
  }
  const kept = [...seen.values()].filter((entry) => !once || entry.count === 1).map((entry) => [...entry.record]);
  if (kept.length === 0) return error('#CALC!');
  return arrayOf(byCol ? transpose(kept) : kept);
});

type WildcardToken = { kind: 'star' } | { kind: 'any' } | { kind: 'char'; value: string };

/** Compiles an Excel wildcard pattern (`*`, `?`, `~` to escape) once for linear/polynomial matching with dotAll semantics. */
function compileWildcard(pattern: string): WildcardToken[] {
  const tokens: WildcardToken[] = [];
  const lower = pattern.toLowerCase();
  for (let index = 0; index < lower.length; index += 1) {
    const char = lower[index]!;
    if (char === '~' && index + 1 < lower.length) {
      index += 1;
      tokens.push({ kind: 'char', value: lower[index]! });
    } else if (char === '*') {
      if (tokens[tokens.length - 1]?.kind !== 'star') tokens.push({ kind: 'star' });
    } else if (char === '?') {
      tokens.push({ kind: 'any' });
    } else {
      tokens.push({ kind: 'char', value: char });
    }
  }
  return tokens;
}

/** Matches text against a compiled Excel wildcard (case-insensitive, `*`/`?` match newlines, zero ReDoS). */
function matchWildcard(tokens: readonly WildcardToken[], text: string): boolean {
  const s = text.toLowerCase();
  let pi = 0;
  let si = 0;
  let starPi = -1;
  let starSi = 0;
  while (si < s.length) {
    const token = tokens[pi];
    if (token !== undefined && (token.kind === 'any' || (token.kind === 'char' && token.value === s[si]))) {
      pi += 1;
      si += 1;
    } else if (token !== undefined && token.kind === 'star') {
      starPi = pi;
      starSi = si;
      pi += 1;
    } else if (starPi !== -1) {
      pi = starPi + 1;
      starSi += 1;
      si = starSi;
    } else {
      return false;
    }
  }
  while (pi < tokens.length && tokens[pi]!.kind === 'star') pi += 1;
  return pi === tokens.length;
}

/** Finds where a value sits in a list, by the match and search modes of `XLOOKUP` / `XMATCH`. */
function locate(target: Item, keys: readonly Item[], matchMode: number, searchMode: number): number {
  const order = keys.map((_, index) => index);
  if (searchMode < 0) order.reverse();

  const compiled = matchMode === 2 && typeof target === 'string' ? compileWildcard(target) : undefined;
  const exact = (key: Item): boolean =>
    compiled !== undefined && typeof key === 'string' ? matchWildcard(compiled, key) : equalItems(target, key);
  const found = order.find((index) => exact(keys[index] ?? null));
  if (found !== undefined || matchMode === 0 || matchMode === 2) return found ?? -1;

  // The nearest neighbour of the same kind: the largest below, or the smallest above.
  const effectiveTarget: Item = target === null ? 0 : target;
  let best = -1;
  for (const index of order) {
    const key = keys[index] ?? null;
    if (key === null || isError(key) || typeof key !== typeof effectiveTarget) continue;
    const side = compareItems(key, effectiveTarget);
    if (matchMode === -1 ? side >= 0 : side <= 0) continue;
    if (best === -1 || (matchMode === -1 ? compareItems(key, keys[best] ?? null) > 0 : compareItems(key, keys[best] ?? null) < 0)) {
      best = index;
    }
  }
  return best;
}

register('XLOOKUP', ([lookup, lookupArray, returnArray, ifNotFound, matchArg, searchArg]) => {
  if (lookup === undefined || lookupArray === undefined || returnArray === undefined) return error('#VALUE!');
  const matchMode = integer(matchArg, 0);
  const searchMode = integer(searchArg, 1);
  if (isError(matchMode)) return matchMode;
  if (isError(searchMode)) return searchMode;
  if (![-1, 0, 1, 2].includes(matchMode) || ![1, -1, 2, -2].includes(searchMode)) return error('#VALUE!');
  if (matchMode === 2 && Math.abs(searchMode) === 2) return error('#VALUE!');

  const lookupRows = toRows(lookupArray);
  const returned = toRows(returnArray);
  const singleCellLookup = lookupRows.length === 1 && widthOf(lookupRows) === 1;
  const vertical = singleCellLookup ? returned.length === 1 : widthOf(lookupRows) === 1;
  if (!singleCellLookup && !vertical && lookupRows.length !== 1) return error('#VALUE!');
  if (singleCellLookup && returned.length !== 1 && widthOf(returned) !== 1) return error('#VALUE!');
  const keys = items(lookupArray);
  if (!singleCellLookup && (vertical ? returned.length !== keys.length : widthOf(returned) !== keys.length)) {
    return error('#VALUE!');
  }

  const pick = (index: number): Value =>
    vertical ? arrayOf([[...(returned[index] ?? [])]]) : arrayOf(returned.map((row) => [row[index] ?? error('#N/A')]));
  const missing = (): Value => (ifNotFound === undefined ? error('#N/A') : ifNotFound);
  const resolve = (target: Item): Value => {
    if (isError(target)) return target;
    const index = locate(target, keys, matchMode, searchMode);
    return index < 0 ? missing() : pick(index);
  };

  if (!isMultiCellArray(lookup)) {
    const target = isArray(lookup) ? (lookup.rows[0]?.[0] ?? null) : isLambda(lookup) ? error('#CALC!') : lookup;
    return resolve(target);
  }
  // Several values to look up: each answers with a single value, in the shape of the question.
  return arrayOf(
    lookup.rows.map((row) =>
      row.map((target) => {
        const answer = resolve(target);
        return isMultiCellArray(answer) || isLambda(answer) ? error('#VALUE!') : singleOf(answer);
      }),
    ),
  );
});

register('XMATCH', ([lookup, lookupArray, matchArg, searchArg]) => {
  if (lookup === undefined || lookupArray === undefined) return error('#VALUE!');
  const matchMode = integer(matchArg, 0);
  const searchMode = integer(searchArg, 1);
  if (isError(matchMode)) return matchMode;
  if (isError(searchMode)) return searchMode;
  if (![-1, 0, 1, 2].includes(matchMode) || ![1, -1, 2, -2].includes(searchMode)) return error('#VALUE!');
  if (matchMode === 2 && Math.abs(searchMode) === 2) return error('#VALUE!');

  const lookupRows = toRows(lookupArray);
  if (widthOf(lookupRows) !== 1 && lookupRows.length !== 1) return error('#VALUE!');
  const keys = items(lookupArray);
  const resolve = (target: Item): Item => {
    if (isError(target)) return target;
    const index = locate(target, keys, matchMode, searchMode);
    return index < 0 ? error('#N/A') : index + 1;
  };
  if (!isMultiCellArray(lookup)) {
    const target = isArray(lookup) ? (lookup.rows[0]?.[0] ?? null) : isLambda(lookup) ? error('#CALC!') : lookup;
    return resolve(target);
  }
  return arrayOf(lookup.rows.map((row) => row.map(resolve)));
});

// ---------------------------------------------------------------------------
// Lambda helpers
// ---------------------------------------------------------------------------

register('MAP', (args, context) => {
  const lambda = lambdaOf(args[args.length - 1]);
  if (isError(lambda)) return lambda;
  const arrays = args.slice(0, -1);
  if (arrays.length === 0 || arrays.some((arg) => arg === undefined)) return error('#VALUE!');
  const shapes = (arrays as Value[]).map(toRows);
  const { height, width } = broadcastShape(shapes);
  for (const shape of shapes) {
    if ((shape.length !== 1 && shape.length !== height) || (widthOf(shape) !== 1 && widthOf(shape) !== width)) {
      return error('#VALUE!');
    }
  }
  if (height * width > MAX_ARRAY_CELLS) return error('#NUM!');
  const result: Item[][] = [];
  for (let r = 0; r < height; r += 1) {
    const line: Item[] = [];
    for (let c = 0; c < width; c += 1) {
      if (context.exhausted()) return error('#CALC!');
      const cellArgs = shapes.map((shape) => itemAt(shape, r, c) ?? null);
      line.push(singleOf(context.apply(lambda, cellArgs)));
    }
    result.push(line);
  }
  return arrayOf(result);
});

function folded(args: Args, context: FunctionContext, keepSteps: boolean): Value {
  const lambda = lambdaOf(args[args.length - 1]);
  if (isError(lambda)) return lambda;
  if (args.length < 2 || args.length > 3) return error('#VALUE!');
  const arrayArg = args.length === 3 ? args[1] : args[0];
  if (arrayArg === undefined) return error('#VALUE!');
  const values = items(arrayArg);
  let accumulator: Value = args.length === 3 && args[0] !== undefined ? args[0] : null;
  const steps: Item[] = [];
  for (const item of values) {
    if (context.exhausted()) return error('#CALC!');
    accumulator = context.apply(lambda, [accumulator, item]);
    if (keepSteps) steps.push(singleOf(accumulator));
  }
  if (keepSteps) {
    const shape = toRows(arrayArg);
    const width = widthOf(shape);
    return arrayOf(shape.map((_, r) => steps.slice(r * width, (r + 1) * width)));
  }
  return accumulator;
}
register('REDUCE', (args, context) => folded(args, context, false));
register('SCAN', (args, context) => folded(args, context, true));

register('BYROW', ([array, lambdaArg], context) => {
  const lambda = lambdaOf(lambdaArg);
  if (isError(lambda) || array === undefined) return error('#VALUE!');
  const rows = toRows(array);
  const out: Item[][] = [];
  for (const row of rows) {
    if (context.exhausted()) return error('#CALC!');
    out.push([singleOf(context.apply(lambda, [arrayOf([[...row]])]))]);
  }
  return arrayOf(out);
});

register('BYCOL', ([array, lambdaArg], context) => {
  const lambda = lambdaOf(lambdaArg);
  if (isError(lambda) || array === undefined) return error('#VALUE!');
  const columns = transpose(toRows(array));
  const out: Item[] = [];
  for (const column of columns) {
    if (context.exhausted()) return error('#CALC!');
    out.push(singleOf(context.apply(lambda, [arrayOf(column.map((item) => [item]))])));
  }
  return arrayOf([out]);
});

register('MAKEARRAY', ([rowsArg, colsArg, lambdaArg], context) => {
  const lambda = lambdaOf(lambdaArg);
  const rows = integer(rowsArg, 0);
  const cols = integer(colsArg, 0);
  if (isError(lambda)) return lambda;
  if (isError(rows)) return rows;
  if (isError(cols)) return cols;
  if (rows < 1 || cols < 1) return error('#CALC!');
  if (rows * cols > MAX_ARRAY_CELLS) return error('#NUM!');
  const out: Item[][] = [];
  for (let r = 0; r < rows; r += 1) {
    const line: Item[] = [];
    for (let c = 0; c < cols; c += 1) {
      if (context.exhausted()) return error('#CALC!');
      line.push(singleOf(context.apply(lambda, [r + 1, c + 1])));
    }
    out.push(line);
  }
  return arrayOf(out);
});

registerExtraFunctions(register);
registerPalier4Functions(register);
