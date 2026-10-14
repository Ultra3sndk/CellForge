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

import {
  MAX_ARRAY_CELLS,
  arrayOf,
  compareItems,
  equalItems,
  error,
  isArray,
  isError,
  isLambda,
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
}

/** A function of the evaluator. */
export type SheetFunction = (args: readonly (Value | undefined)[], context: FunctionContext) => Value;

type Args = readonly (Value | undefined)[];

/** Every function by upper-case name. */
export const FUNCTIONS = new Map<string, SheetFunction>();

function register(names: string | readonly string[], implementation: SheetFunction): void {
  for (const name of typeof names === 'string' ? [names] : names) FUNCTIONS.set(name, implementation);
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
  return toRows(value).flat();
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
  if (isArray(value)) return error('#CALC!');
  return value;
}

// ---------------------------------------------------------------------------
// Scalar and aggregate functions
// ---------------------------------------------------------------------------

/**
 * Collects the numbers an aggregate works on.
 *
 * Inside an array only numbers count — text, logicals and blanks are skipped, as for a range —
 * while an argument written directly is converted. An error stops everything.
 */
function collectNumbers(args: Args): number[] | FormulaError {
  const numbers: number[] = [];
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isLambda(arg)) return error('#CALC!');
    if (isArray(arg)) {
      for (const item of arg.rows.flat()) {
        if (isError(item)) return item;
        if (typeof item === 'number') numbers.push(item);
      }
      continue;
    }
    const number = toNumber(arg);
    if (isError(number)) return number;
    numbers.push(number);
  }
  return numbers;
}

register('SUM', (args) => {
  const numbers = collectNumbers(args);
  return isError(numbers) ? numbers : numbers.reduce((total, n) => total + n, 0);
});
register('SUMPRODUCT', (args) => {
  // Arrays of one shape multiplied cell by cell and added; anything that is not a number counts as zero.
  const shapes = args.map((arg) => (arg === undefined || isLambda(arg) ? undefined : toRows(arg)));
  if (shapes.length === 0 || shapes.some((rows) => rows === undefined)) return error('#VALUE!');
  const first = shapes[0]!;
  if (shapes.some((rows) => rows!.length !== first.length || widthOf(rows!) !== widthOf(first))) return error('#VALUE!');
  let total = 0;
  for (let row = 0; row < first.length; row += 1) {
    for (let column = 0; column < widthOf(first); column += 1) {
      let product = 1;
      for (const rows of shapes) {
        const item = rows![row]![column];
        if (isError(item)) return item;
        product *= typeof item === 'number' ? item : 0;
      }
      total += product;
    }
  }
  return total;
});
register('AVERAGE', (args) => {
  const numbers = collectNumbers(args);
  if (isError(numbers)) return numbers;
  return numbers.length === 0 ? error('#DIV/0!') : numbers.reduce((total, n) => total + n, 0) / numbers.length;
});
register('MIN', (args) => {
  const numbers = collectNumbers(args);
  return isError(numbers) ? numbers : numbers.length === 0 ? 0 : Math.min(...numbers);
});
register('MAX', (args) => {
  const numbers = collectNumbers(args);
  return isError(numbers) ? numbers : numbers.length === 0 ? 0 : Math.max(...numbers);
});
register('COUNT', (args) => {
  let count = 0;
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isArray(arg)) count += arg.rows.flat().filter((item) => typeof item === 'number').length;
    else if (!isLambda(arg) && !isError(arg) && !isError(toNumber(arg)) && arg !== null) count += 1;
  }
  return count;
});
register('COUNTA', (args) => {
  let count = 0;
  for (const arg of args) {
    if (arg === undefined) continue;
    count += isArray(arg) ? arg.rows.flat().filter((item) => item !== null).length : arg === null ? 0 : 1;
  }
  return count;
});

function logical(args: Args, combine: (values: boolean[]) => boolean): Value {
  const values: boolean[] = [];
  for (const arg of args) {
    if (arg === undefined) continue;
    if (isLambda(arg)) return error('#CALC!');
    if (isArray(arg)) {
      for (const item of arg.rows.flat()) {
        if (isError(item)) return item;
        if (typeof item === 'boolean' || typeof item === 'number') values.push(item === true || (item !== false && item !== 0));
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

numeric1('ABS', (n) => Math.abs(n));
numeric1('INT', (n) => Math.floor(n));
numeric1('SQRT', (n) => (n < 0 ? error('#NUM!') : Math.sqrt(n)));
numeric2('MOD', (a, b) => (b === 0 ? error('#DIV/0!') : a - b * Math.floor(a / b)));
numeric2('POWER', (a, b) => {
  const power = a ** b;
  return Number.isFinite(power) ? power : error('#NUM!');
});
numeric2(
  'ROUND',
  (n, digits) => {
    const factor = 10 ** Math.trunc(digits);
    const scaled = Math.abs(n) * factor;
    // Half away from zero, as a sheet rounds, with the tiny excess that binary fractions carry removed.
    const rounded = Math.round(Number((scaled + Number.EPSILON * scaled).toPrecision(15)));
    return (Math.sign(n) * rounded) / factor;
  },
  0,
);
text1('LEN', (text) => text.length);
text1('UPPER', (text) => text.toUpperCase());
text1('LOWER', (text) => text.toLowerCase());
text1('TRIM', (text) => text.trim().replace(/ {2,}/g, ' '));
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

register('ROWS', ([value]) => (value === undefined ? error('#VALUE!') : isError(value) ? value : toRows(value).length));
register('COLUMNS', ([value]) =>
  value === undefined ? error('#VALUE!') : isError(value) ? value : widthOf(toRows(value)),
);
register('TRANSPOSE', ([value]) => (value === undefined ? error('#VALUE!') : arrayOf(transpose(toRows(value)))));

register('INDEX', ([array, rowArg, colArg]) => {
  if (array === undefined) return error('#VALUE!');
  const rows = toRows(array);
  const row = integer(rowArg, 0);
  if (isError(row)) return row;
  // A one-row array takes its single index as a column, which is how `INDEX({1,2,3}, 2)` reads.
  const single = rows.length === 1 && colArg === undefined && widthOf(rows) > 1;
  const col = integer(single ? rowArg : colArg, 0);
  if (isError(col)) return col;
  const r = single ? 0 : row;
  if (r < 0 || col < 0 || r > rows.length || col > widthOf(rows)) return error('#REF!');
  if (r === 0 && col === 0) return arrayOf(rows.map((line) => [...line]));
  if (r === 0) return arrayOf(rows.map((line) => [line[col - 1] ?? error('#REF!')]));
  if (col === 0) return arrayOf([[...(rows[r - 1] ?? [])]]);
  return rows[r - 1]?.[col - 1] ?? error('#REF!');
});

function stack(args: Args, vertical: boolean): Value {
  const blocks = args.map((arg) => (arg === undefined ? undefined : toRows(arg)));
  if (blocks.some((block) => block === undefined)) return error('#VALUE!');
  const parts = blocks as Item[][][];
  if (vertical) {
    const width = Math.max(...parts.map(widthOf));
    return arrayOf(parts.flatMap((part) => part.map((row) => Array.from({ length: width }, (_, c) => row[c] ?? error('#N/A')))));
  }
  const height = Math.max(...parts.map((part) => part.length));
  return arrayOf(
    Array.from({ length: height }, (_, r) => parts.flatMap((part) => Array.from({ length: widthOf(part) }, (_, c) => part[r]?.[c] ?? error('#N/A')))),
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
  return arrayOf(Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => start + (r * cols + c) * step)));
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

  const verdicts = marks.flat().map(keeps);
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
    by.push(key.flat());
    const order = integer(rest[at + 1], 1);
    if (isError(order)) return order;
    if (order !== 1 && order !== -1) return error('#VALUE!');
    descending.push(order === -1);
  }
  const records = vertical ? rows : transpose(rows);
  const sorted = sortRecords(records, by, descending);
  return arrayOf(vertical ? sorted.map((row) => [...row]) : transpose(sorted));
});

/** A comparable spelling of an item, so records can be counted. */
function identity(item: Item): string {
  if (item === null) return 'z';
  if (isError(item)) return `e:${item.code}`;
  if (typeof item === 'number') return `n:${item}`;
  if (typeof item === 'boolean') return `b:${item}`;
  return `s:${item.toLocaleLowerCase()}`;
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
    const key = record.map(identity).join('\u0000');
    const known = seen.get(key);
    if (known === undefined) seen.set(key, { record, count: 1 });
    else known.count += 1;
  }
  const kept = [...seen.values()].filter((entry) => !once || entry.count === 1).map((entry) => [...entry.record]);
  if (kept.length === 0) return error('#CALC!');
  return arrayOf(byCol ? transpose(kept) : kept);
});

/** Turns a wildcard pattern (`*`, `?`, `~` to escape) into a matcher. */
function wildcard(pattern: string): RegExp {
  let source = '';
  for (let index = 0; index < pattern.length; index += 1) {
    const char = pattern[index]!;
    if (char === '~' && index + 1 < pattern.length) {
      index += 1;
      source += pattern[index]!.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    } else if (char === '*') source += '.*';
    else if (char === '?') source += '.';
    else source += char.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }
  return new RegExp(`^${source}$`, 'i');
}

/** Finds where a value sits in a list, by the match and search modes of `XLOOKUP`. */
function locate(target: Item, keys: readonly Item[], matchMode: number, searchMode: number): number {
  const order = keys.map((_, index) => index);
  if (searchMode < 0) order.reverse();

  const exact = (key: Item): boolean =>
    matchMode === 2 && typeof target === 'string' && typeof key === 'string' ? wildcard(target).test(key) : equalItems(target, key);
  const found = order.find((index) => exact(keys[index] ?? null));
  if (found !== undefined || matchMode === 0 || matchMode === 2) return found ?? -1;

  // The nearest neighbour of the same kind: the largest below, or the smallest above.
  let best = -1;
  for (const index of order) {
    const key = keys[index] ?? null;
    if (key === null || isError(key) || typeof key !== typeof target) continue;
    const side = compareItems(key, target);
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

  const lookupRows = toRows(lookupArray);
  const vertical = widthOf(lookupRows) === 1;
  if (!vertical && lookupRows.length !== 1) return error('#VALUE!');
  const keys = lookupRows.flat();
  const returned = toRows(returnArray);
  if (vertical ? returned.length !== keys.length : widthOf(returned) !== keys.length) return error('#VALUE!');

  const pick = (index: number): Value =>
    vertical ? arrayOf([[...(returned[index] ?? [])]]) : arrayOf(returned.map((row) => [row[index] ?? error('#N/A')]));
  const missing = (): Value => (ifNotFound === undefined ? error('#N/A') : ifNotFound);
  const resolve = (target: Item): Value => {
    if (isError(target)) return target;
    const index = locate(target, keys, matchMode, searchMode);
    return index < 0 ? missing() : pick(index);
  };

  if (!isArray(lookup)) return resolve(isLambda(lookup) ? error('#CALC!') : lookup);
  // Several values to look up: each answers with a single value, in the shape of the question.
  return arrayOf(
    lookup.rows.map((row) =>
      row.map((target) => {
        const answer = resolve(target);
        return isArray(answer) || isLambda(answer) ? error('#VALUE!') : answer;
      }),
    ),
  );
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
  const first = shapes[0]!;
  if (shapes.some((shape) => shape.length !== first.length || widthOf(shape) !== widthOf(first))) return error('#VALUE!');
  return arrayOf(first.map((row, r) => row.map((_, c) => singleOf(context.apply(lambda, shapes.map((shape) => shape[r]?.[c] ?? null))))));
});

function folded(args: Args, context: FunctionContext, keepSteps: boolean): Value {
  const lambda = lambdaOf(args[args.length - 1]);
  if (isError(lambda)) return lambda;
  if (args.length < 2 || args.length > 3) return error('#VALUE!');
  const arrayArg = args.length === 3 ? args[1] : args[0];
  if (arrayArg === undefined) return error('#VALUE!');
  const values = items(arrayArg);
  let accumulator: Value | undefined = args.length === 3 ? args[0] : undefined;
  const steps: Item[] = [];
  for (const item of values) {
    accumulator = accumulator === undefined ? item : context.apply(lambda, [accumulator, item]);
    if (isError(accumulator) && !keepSteps) return accumulator;
    if (keepSteps) steps.push(singleOf(accumulator));
  }
  if (keepSteps) {
    const shape = toRows(arrayArg);
    const width = widthOf(shape);
    return arrayOf(shape.map((_, r) => steps.slice(r * width, (r + 1) * width)));
  }
  return accumulator ?? error('#CALC!');
}
register('REDUCE', (args, context) => folded(args, context, false));
register('SCAN', (args, context) => folded(args, context, true));

register('BYROW', ([array, lambdaArg], context) => {
  const lambda = lambdaOf(lambdaArg);
  if (isError(lambda) || array === undefined) return error('#VALUE!');
  return arrayOf(toRows(array).map((row) => [singleOf(context.apply(lambda, [arrayOf([[...row]])]))]));
});

register('BYCOL', ([array, lambdaArg], context) => {
  const lambda = lambdaOf(lambdaArg);
  if (isError(lambda) || array === undefined) return error('#VALUE!');
  return arrayOf([transpose(toRows(array)).map((column) => singleOf(context.apply(lambda, [arrayOf(column.map((item) => [item]))])))]);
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
  return arrayOf(Array.from({ length: rows }, (_, r) => Array.from({ length: cols }, (_, c) => singleOf(context.apply(lambda, [r + 1, c + 1])))));
});
