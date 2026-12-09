/**
 * Saved imports ("queries"), independent of any file format.
 *
 * A query is a definition — a source, an ordered list of simple steps, a
 * destination — and this module owns what happens after the text of the source
 * has been parsed into a table: running the steps and writing the result into a
 * worksheet. Reading the source (a file, a web page) and parsing CSV or JSON
 * belong to the file layer, which has the parsers and a host to ask.
 *
 * The steps are the useful few of Power Query — select, remove and rename
 * columns, filter, sort, keep or skip rows, change a column's type, remove
 * duplicates — each one a plain record, so a definition can be saved, shown and
 * compared. A step that cannot run (a column that is not there, a value that is
 * not a number) is an error naming the step: a query never writes a result it
 * could not compute.
 */

import {
  COLUMN_COUNT,
  ROW_COUNT,
  formatRangeA1,
  normalizeRange,
  parseCellKey,
  parseRange,
  toCellKey,
  type CellRange,
} from './address.js';
import { clonePlain } from './clone.js';
import type {
  CellModel,
  QueryFilterOperator,
  QueryLoadedModel,
  QueryModel,
  QuerySourceModel,
  QueryStepModel,
  QueryValue,
  SheetModel,
  WorkbookModel,
} from './types.js';
import { toCellModel } from './values.js';
import { addSheet, isValidSheetName, sheetByName } from './workbook.js';

/** A number every reader agrees on: no thousands separator, no locale. */
const PLAIN_NUMBER = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/;

/** Ambiguous English-thousands vs decimal-comma form like `1,000` or `12,345`. */
const AMBIGUOUS_COMMA_THOUSANDS = /^[+-]?[1-9]\d{0,2},\d{3}$/;

/** Operators that compare with no value. */
const UNARY_OPERATORS: ReadonlySet<QueryFilterOperator> = new Set(['isEmpty', 'notEmpty']);

/** Every operator, for validating a definition that came from a file. */
const OPERATORS: ReadonlySet<string> = new Set([
  'eq',
  'ne',
  'gt',
  'ge',
  'lt',
  'le',
  'contains',
  'startsWith',
  'endsWith',
  'isEmpty',
  'notEmpty',
]);

/** A table a query works on: named columns and rows of values. */
export interface QueryTable {
  columns: string[];
  rows: QueryValue[][];
}

/** A query that cannot be defined, run or loaded. */
export class QueryError extends Error {
  /** 0-based position of the step that failed, when a step did. */
  readonly step: number | undefined;

  constructor(message: string, step?: number) {
    super(step === undefined ? message : `Step ${step + 1}: ${message}`);
    this.name = 'QueryError';
    this.step = step;
  }
}

/**
 * Gives column names that are unique and never empty.
 *
 * An empty name becomes `Column<n>` (its 1-based position) and a repeated name
 * gets `.1`, `.2`… the way Power Query numbers duplicates, so every column can be
 * named by a step.
 *
 * @param names Names as the source stated them.
 * @returns One usable name per input, in order.
 */
export function uniqueQueryColumnNames(names: readonly string[]): string[] {
  const taken = new Set<string>();
  const result: string[] = [];
  names.forEach((raw, index) => {
    const base = raw.trim() === '' ? `Column${index + 1}` : raw;
    let name = base;
    for (let suffix = 1; taken.has(name); suffix += 1) name = `${base}.${suffix}`;
    taken.add(name);
    result.push(name);
  });
  return result;
}

/**
 * Copies a query so later edits cannot reach the original.
 *
 * A definition is plain data (strings, numbers, booleans, lists), which is what
 * makes a structured copy exact.
 *
 * @param query Query to copy.
 * @returns An independent copy.
 */
export function cloneQuery(query: QueryModel): QueryModel {
  return clonePlain(query);
}

/**
 * Checks a definition and says what is wrong with it.
 *
 * A definition can come from a file, so nothing about its shape is assumed.
 *
 * @param query Definition to check.
 * @returns One message per problem; empty when the definition is usable.
 */
export function validateQuery(query: QueryModel): string[] {
  if (query === null || typeof query !== 'object') return ['The query is not an object.'];
  const problems: string[] = [];
  if (typeof query.name !== 'string' || query.name.trim() === '') problems.push('The query has no name.');
  const source: Partial<QuerySourceModel> =
    query.source !== null && typeof query.source === 'object' ? query.source : {};
  if (source.kind !== 'file' && source.kind !== 'web') problems.push('The source is neither a file nor a web page.');
  if (typeof source.location !== 'string' || source.location.trim() === '') problems.push('The source has no location.');
  if (source.kind === 'web' && typeof source.location === 'string' && !/^https?:\/\//i.test(source.location.trim())) {
    problems.push('A web source must be an http:// or https:// address.');
  }
  if (source.format !== 'csv' && source.format !== 'json' && source.format !== 'html') {
    problems.push('The source format must be CSV, JSON, or HTML.');
  }
  if (source.delimiter !== undefined && (typeof source.delimiter !== 'string' || source.delimiter.length !== 1)) {
    problems.push('A delimiter is one character.');
  }
  if (!Array.isArray(query.steps)) {
    problems.push('The steps are not a list.');
  } else {
    query.steps.forEach((step, index) => {
      const problem = stepProblem(step);
      if (problem !== undefined) problems.push(`Step ${index + 1}: ${problem}`);
    });
  }
  const load =
    query.load !== null && typeof query.load === 'object'
      ? (query.load as Partial<QueryModel['load']>)
      : undefined;
  if (load === undefined || typeof load.sheet !== 'string' || !isValidSheetName(load.sheet)) {
    problems.push('The destination is not a valid worksheet name.');
  }
  if (load?.anchor !== undefined && (typeof load.anchor !== 'string' || parseCellKey(load.anchor) === undefined)) {
    problems.push('The anchor is not a cell address.');
  }
  return problems;
}

/**
 * Says what is wrong with one step's shape.
 *
 * @param step Step to check.
 * @returns A message, or `undefined` when the step is well formed.
 */
function stepProblem(step: QueryStepModel): string | undefined {
  if (step === null || typeof step !== 'object') return 'the step is not an object.';
  const isNames = (value: unknown): boolean =>
    Array.isArray(value) && value.length > 0 && value.every((entry) => typeof entry === 'string');
  const isCount = (value: unknown): boolean => typeof value === 'number' && Number.isInteger(value) && value >= 0;
  switch (step.kind) {
    case 'selectColumns':
    case 'removeColumns':
      return isNames(step.columns) ? undefined : 'it needs a list of column names.';
    case 'renameColumns':
      return Array.isArray(step.renames) &&
        step.renames.length > 0 &&
        step.renames.every(
          (entry) =>
            entry !== null &&
            typeof entry === 'object' &&
            typeof entry.from === 'string' &&
            typeof entry.to === 'string' &&
            entry.to.trim() !== '',
        )
        ? undefined
        : 'it needs a list of renames, each with a new name.';
    case 'filterRows':
      if (typeof step.column !== 'string') return 'it needs a column.';
      if (!OPERATORS.has(step.op)) return `unknown comparison "${String(step.op)}".`;
      return UNARY_OPERATORS.has(step.op) || step.value !== undefined ? undefined : 'it needs a value to compare with.';
    case 'sortRows':
      return typeof step.column === 'string' ? undefined : 'it needs a column.';
    case 'keepRows':
    case 'skipRows':
      return isCount(step.count) ? undefined : 'the count must be a whole number, zero or more.';
    case 'changeType':
      return typeof step.column === 'string' && ['number', 'text', 'boolean'].includes(step.to)
        ? undefined
        : 'it needs a column and a type (number, text or boolean).';
    case 'removeDuplicates':
      return step.columns === undefined || isNames(step.columns) ? undefined : 'the columns must be a list of names.';
    case 'addColumn':
      return typeof step.name === 'string' && step.name.trim() !== '' && typeof step.expression === 'string' && step.expression.trim() !== ''
        ? undefined
        : 'it needs a new column name and an expression.';
    case 'groupBy':
      return Array.isArray(step.groupColumns) &&
        Array.isArray(step.aggregations) &&
        step.aggregations.length > 0 &&
        step.aggregations.every(
          (agg) =>
            typeof agg.column === 'string' &&
            typeof agg.as === 'string' &&
            agg.as.trim() !== '' &&
            ['sum', 'count', 'avg', 'min', 'max'].includes(agg.op),
        )
        ? undefined
        : 'it needs group columns and at least one valid aggregation.';
    case 'mergeQuery':
      return typeof step.otherQuery === 'string' &&
        step.otherQuery.trim() !== '' &&
        typeof step.leftKey === 'string' &&
        typeof step.rightKey === 'string' &&
        (step.joinKind === 'left' || step.joinKind === 'inner')
        ? undefined
        : 'it needs another query name, left/right key columns, and a join kind.';
    case 'appendQuery':
      return typeof step.otherQuery === 'string' && step.otherQuery.trim() !== ''
        ? undefined
        : 'it needs another query name to append.';
    default:
      return `unknown step "${String((step as { kind?: unknown }).kind)}".`;
  }
}

/**
 * Builds a query.
 *
 * @param definition Name, source and what is optional: steps, destination.
 * @returns The query, destination defaulting to a sheet named like the query.
 * @throws QueryError when the definition is not usable.
 */
export function createQuery(definition: {
  name: string;
  source: QuerySourceModel;
  steps?: QueryStepModel[];
  load?: QueryModel['load'];
}): QueryModel {
  const query: QueryModel = {
    name: definition.name.trim(),
    source: { ...definition.source },
    steps: clonePlain(definition.steps ?? []),
    load: { ...(definition.load ?? { sheet: definition.name.trim().slice(0, 31) }) },
  };
  const problems = validateQuery(query);
  if (problems.length > 0) throw new QueryError(problems.join(' '));
  return query;
}

/**
 * Lists a workbook's queries.
 *
 * @param workbook Workbook to read.
 * @returns The queries, in the order they were added.
 */
export function listQueries(workbook: WorkbookModel): readonly QueryModel[] {
  return workbook.queries ?? [];
}

/**
 * Finds a query by name.
 *
 * @param workbook Workbook to read.
 * @param name Query name, compared without regard to case.
 * @returns The query, or `undefined`.
 */
export function getQuery(workbook: WorkbookModel, name: string): QueryModel | undefined {
  const wanted = name.toLocaleLowerCase();
  return (workbook.queries ?? []).find((query) => query.name.toLocaleLowerCase() === wanted);
}

/**
 * Adds a query to a workbook.
 *
 * @param workbook Workbook to edit.
 * @param query Query to add.
 * @returns The stored query.
 * @throws QueryError when the query is unusable or its name is taken.
 */
export function addQuery(workbook: WorkbookModel, query: QueryModel): QueryModel {
  const problems = validateQuery(query);
  if (problems.length > 0) throw new QueryError(problems.join(' '));
  if (getQuery(workbook, query.name) !== undefined) throw new QueryError(`A query named "${query.name}" already exists.`);
  const stored = cloneQuery(query);
  (workbook.queries ??= []).push(stored);
  return stored;
}

/**
 * Replaces a query, keeping its place in the list.
 *
 * What the old definition last wrote is kept unless the destination moved, so the
 * next refresh still clears the right cells.
 *
 * @param workbook Workbook to edit.
 * @param name Name of the query to replace.
 * @param query New definition.
 * @returns The stored query.
 * @throws QueryError when the query does not exist, is unusable or takes another query's name.
 */
export function replaceQuery(workbook: WorkbookModel, name: string, query: QueryModel): QueryModel {
  const queries = workbook.queries ?? [];
  const wanted = name.toLocaleLowerCase();
  const index = queries.findIndex((entry) => entry.name.toLocaleLowerCase() === wanted);
  if (index < 0) throw new QueryError(`There is no query named "${name}".`);
  const problems = validateQuery(query);
  if (problems.length > 0) throw new QueryError(problems.join(' '));
  const clash = getQuery(workbook, query.name);
  if (clash !== undefined && clash !== queries[index]) throw new QueryError(`A query named "${query.name}" already exists.`);
  const stored = cloneQuery(query);
  const previous = queries[index]!;
  const prevAnchor = parseCellKey(previous.load.anchor ?? 'A1');
  const nextAnchor = parseCellKey(stored.load.anchor ?? 'A1');
  const sameDestination =
    previous.load.sheet.toLocaleLowerCase() === stored.load.sheet.toLocaleLowerCase() &&
    prevAnchor !== undefined &&
    nextAnchor !== undefined &&
    toCellKey(prevAnchor) === toCellKey(nextAnchor);
  if (!sameDestination) {
    delete stored.loaded;
  } else if (stored.loaded === undefined && previous.loaded !== undefined) {
    stored.loaded = { ...previous.loaded };
  }
  queries[index] = stored;
  return stored;
}

/**
 * Removes a query; the cells it wrote stay where they are.
 *
 * @param workbook Workbook to edit.
 * @param name Query name.
 * @returns The removed query.
 * @throws QueryError when there is no such query.
 */
export function removeQuery(workbook: WorkbookModel, name: string): QueryModel {
  const queries = workbook.queries ?? [];
  const wanted = name.toLocaleLowerCase();
  const index = queries.findIndex((entry) => entry.name.toLocaleLowerCase() === wanted);
  if (index < 0) throw new QueryError(`There is no query named "${name}".`);
  const [removed] = queries.splice(index, 1);
  if (queries.length === 0) delete workbook.queries;
  return removed!;
}

/**
 * Finds a column by its exact name.
 *
 * @param table Table to search.
 * @param name Column name.
 * @param step Position of the step asking, for the error.
 * @returns The 0-based column index.
 * @throws QueryError when the column is not there.
 */
function columnIndex(table: QueryTable, name: string, step: number): number {
  const index = table.columns.indexOf(name);
  if (index < 0) {
    const available = table.columns.map((column) => `"${column}"`).join(', ');
    throw new QueryError(`there is no column "${name}" (columns: ${available || 'none'}).`, step);
  }
  return index;
}

/**
 * Reads a value as a number when it plainly is one.
 *
 * @param value Value to read.
 * @returns The number, or `undefined`.
 */
function numberOf(value: QueryValue): number | undefined {
  if (typeof value === 'number') return Number.isFinite(value) ? value : undefined;
  if (typeof value === 'string') {
    const trimmed = value.trim();
    if (PLAIN_NUMBER.test(trimmed)) {
      const parsed = Number(trimmed);
      return Number.isFinite(parsed) ? parsed : undefined;
    }
  }
  return undefined;
}

/**
 * Renders a value as the text a comparison reads.
 *
 * @param value Value to render.
 * @returns The text; empty for an empty value.
 */
function textOf(value: QueryValue): string {
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

/**
 * Tells whether a cell satisfies a filter.
 *
 * Numbers compare as numbers even when one side is text that plainly is a number
 * (`5` against `"5"`), because a CSV column and a step typed by hand rarely agree
 * on that; anything else compares as text.
 *
 * @param cell Value of the row.
 * @param op Comparison.
 * @param value Value to compare with.
 * @param caseSensitive Whether text compares exactly.
 * @returns `true` when the row stays.
 */
function matches(cell: QueryValue, op: QueryFilterOperator, value: QueryValue | undefined, caseSensitive: boolean): boolean {
  const empty = cell === null || cell === '';
  if (op === 'isEmpty') return empty;
  if (op === 'notEmpty') return !empty;

  const wanted = value ?? null;
  const fold = (text: string): string => (caseSensitive ? text : text.toLocaleLowerCase());

  const sameValue = (): boolean => {
    if (empty || wanted === null || wanted === '') return empty && (wanted === null || wanted === '');
    const left = numberOf(cell);
    const right = numberOf(wanted);
    if (left !== undefined && right !== undefined && (typeof cell === 'number' || typeof wanted === 'number')) return left === right;
    return fold(textOf(cell)) === fold(textOf(wanted));
  };

  switch (op) {
    case 'eq':
      return sameValue();
    case 'ne':
      return !sameValue();
    case 'contains':
      return !empty && fold(textOf(cell)).includes(fold(textOf(wanted)));
    case 'startsWith':
      return !empty && fold(textOf(cell)).startsWith(fold(textOf(wanted)));
    case 'endsWith':
      return !empty && fold(textOf(cell)).endsWith(fold(textOf(wanted)));
    default: {
      if (empty || wanted === null || wanted === '') return false;
      const left = numberOf(cell);
      const right = numberOf(wanted);
      let order: number;
      if (left !== undefined && right !== undefined && (typeof cell === 'number' || typeof wanted === 'number')) {
        order = left - right;
      } else if (typeof cell === 'string' && typeof wanted === 'string') {
        const a = fold(cell);
        const b = fold(wanted);
        order = a < b ? -1 : a > b ? 1 : 0;
      } else {
        return false;
      }
      if (op === 'gt') return order > 0;
      if (op === 'ge') return order >= 0;
      if (op === 'lt') return order < 0;
      return order <= 0;
    }
  }
}

/**
 * Orders two values for a sort: numbers, then text, then booleans, empty last.
 *
 * @param left First value.
 * @param right Second value.
 * @returns A negative, zero or positive number.
 */
function compareValues(left: QueryValue, right: QueryValue): number {
  const rank = (value: QueryValue): number =>
    typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : typeof value === 'boolean' ? 2 : 3;
  const byRank = rank(left) - rank(right);
  if (byRank !== 0) return byRank;
  if (typeof left === 'number' && typeof right === 'number') return left - right;
  if (typeof left === 'string' && typeof right === 'string') {
    const a = left.toLocaleLowerCase();
    const b = right.toLocaleLowerCase();
    if (a !== b) return a < b ? -1 : 1;
    return left < right ? -1 : left > right ? 1 : 0;
  }
  if (typeof left === 'boolean' && typeof right === 'boolean') return Number(left) - Number(right);
  return 0;
}

/**
 * Converts one value to a type, refusing what does not convert.
 *
 * @param value Value to convert.
 * @param to Target type.
 * @returns The converted value, or `undefined` when it does not convert.
 */
function convert(value: QueryValue, to: 'number' | 'text' | 'boolean'): QueryValue | undefined {
  if (value === null) return null;
  if (to === 'text') return textOf(value);
  if (typeof value === 'string' && value.trim() === '') return null;
  if (to === 'number') {
    if (typeof value === 'boolean') return value ? 1 : 0;
    if (typeof value === 'string') {
      const trimmed = value.trim();
      if (trimmed.includes(',')) {
        // Reject ambiguous grouping forms such as "1,000" (or multiple commas / mixed separators)
        // instead of silently turning 1,000 into 1.
        if (
          trimmed.includes('.') ||
          trimmed.indexOf(',') !== trimmed.lastIndexOf(',') ||
          AMBIGUOUS_COMMA_THOUSANDS.test(trimmed)
        ) {
          return undefined;
        }
        return numberOf(trimmed.replace(',', '.'));
      }
      return numberOf(trimmed);
    }
    return numberOf(value);
  }
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  const word = value.trim().toLocaleLowerCase();
  if (['true', 'vrai', 'yes', 'oui', '1'].includes(word)) return true;
  if (['false', 'faux', 'no', 'non', '0'].includes(word)) return false;
  return undefined;
}

/**
 * Runs the steps of a query on a table.
 *
 * The input is not modified.
 *
 * @param input Table the source produced.
 * @param steps Steps, in order.
 * @returns The resulting table.
 * @throws QueryError naming the first step that cannot run.
 */
export function applyQuerySteps(
  input: QueryTable,
  steps: readonly QueryStepModel[],
  relatedTables?: ReadonlyMap<string, QueryTable>,
): QueryTable {
  let table: QueryTable = { columns: [...input.columns], rows: input.rows.map((row) => [...row]) };

  steps.forEach((step, position) => {
    const problem = stepProblem(step);
    if (problem !== undefined) throw new QueryError(problem, position);

    switch (step.kind) {
      case 'selectColumns': {
        if (new Set(step.columns).size !== step.columns.length) throw new QueryError('a column is listed twice.', position);
        const indexes = step.columns.map((name) => columnIndex(table, name, position));
        table = { columns: [...step.columns], rows: table.rows.map((row) => indexes.map((index) => row[index] ?? null)) };
        break;
      }
      case 'removeColumns': {
        const drop = new Set(step.columns.map((name) => columnIndex(table, name, position)));
        const keep = table.columns.map((_, index) => index).filter((index) => !drop.has(index));
        table = {
          columns: keep.map((index) => table.columns[index]!),
          rows: table.rows.map((row) => keep.map((index) => row[index] ?? null)),
        };
        break;
      }
      case 'renameColumns': {
        const columns = [...table.columns];
        for (const rename of step.renames) columns[columnIndex(table, rename.from, position)] = rename.to;
        const seen = new Set<string>();
        for (const name of columns) {
          if (seen.has(name)) throw new QueryError(`two columns would be named "${name}".`, position);
          seen.add(name);
        }
        table = { columns, rows: table.rows };
        break;
      }
      case 'filterRows': {
        const index = columnIndex(table, step.column, position);
        table = {
          columns: table.columns,
          rows: table.rows.filter((row) => matches(row[index] ?? null, step.op, step.value, step.caseSensitive === true)),
        };
        break;
      }
      case 'sortRows': {
        const index = columnIndex(table, step.column, position);
        const direction = step.descending === true ? -1 : 1;
        // Empty cells sort last in both directions, as in Excel; ties keep their input order.
        const keyed = table.rows.map((row, order) => ({ row, order }));
        keyed.sort((a, b) => {
          const left = a.row[index] ?? null;
          const right = b.row[index] ?? null;
          const leftEmpty = left === null || left === '';
          const rightEmpty = right === null || right === '';
          if (leftEmpty || rightEmpty) return leftEmpty === rightEmpty ? a.order - b.order : leftEmpty ? 1 : -1;
          return direction * compareValues(left, right) || a.order - b.order;
        });
        table = { columns: table.columns, rows: keyed.map((entry) => entry.row) };
        break;
      }
      case 'keepRows':
        table = { columns: table.columns, rows: table.rows.slice(0, step.count) };
        break;
      case 'skipRows':
        table = { columns: table.columns, rows: table.rows.slice(step.count) };
        break;
      case 'changeType': {
        const index = columnIndex(table, step.column, position);
        const rows = table.rows.map((row, rowIndex) => {
          const converted = convert(row[index] ?? null, step.to);
          if (converted === undefined) {
            throw new QueryError(
              `"${textOf(row[index] ?? null)}" in column "${step.column}" (row ${rowIndex + 1}) is not a ${step.to}.`,
              position,
            );
          }
          const copy = [...row];
          copy[index] = converted;
          return copy;
        });
        table = { columns: table.columns, rows };
        break;
      }
      case 'removeDuplicates': {
        const indexes = (step.columns ?? table.columns).map((name) => columnIndex(table, name, position));
        const seen = new Set<string>();
        table = {
          columns: table.columns,
          rows: table.rows.filter((row) => {
            const key = JSON.stringify(indexes.map((index) => row[index] ?? null));
            if (seen.has(key)) return false;
            seen.add(key);
            return true;
          }),
        };
        break;
      }
      case 'addColumn': {
        if (table.columns.includes(step.name)) {
          throw new QueryError(`column "${step.name}" already exists.`, position);
        }
        const computedRows = table.rows.map((row) => [...row, evaluateColumnExpression(step.expression, table.columns, row)]);
        table = { columns: [...table.columns, step.name], rows: computedRows };
        break;
      }
      case 'groupBy': {
        const groupIdxs = step.groupColumns.map((name) => columnIndex(table, name, position));
        const aggSpecs = step.aggregations.map((agg) => ({
          idx: columnIndex(table, agg.column, position),
          op: agg.op,
          as: agg.as,
        }));
        const buckets = new Map<string, { groupVals: QueryValue[]; rows: QueryValue[][] }>();
        for (const row of table.rows) {
          const groupVals = groupIdxs.map((idx) => row[idx] ?? null);
          const key = JSON.stringify(groupVals);
          let entry = buckets.get(key);
          if (entry === undefined) {
            entry = { groupVals, rows: [] };
            buckets.set(key, entry);
          }
          entry.rows.push(row);
        }
        const outRows: QueryValue[][] = [];
        for (const { groupVals, rows } of buckets.values()) {
          const aggVals = aggSpecs.map((spec) => aggregateQueryColumn(rows, spec.idx, spec.op));
          outRows.push([...groupVals, ...aggVals]);
        }
        table = {
          columns: [...step.groupColumns, ...aggSpecs.map((s) => s.as)],
          rows: outRows,
        };
        break;
      }
      case 'mergeQuery': {
        const right = findRelatedTable(relatedTables, step.otherQuery);
        if (right === undefined) {
          throw new QueryError(`related query "${step.otherQuery}" is not loaded.`, position);
        }
        table = mergeQueryTables(table, right, {
          leftKey: step.leftKey,
          rightKey: step.rightKey,
          joinKind: step.joinKind,
          ...(step.selectColumns === undefined ? {} : { selectColumns: step.selectColumns }),
        });
        break;
      }
      case 'appendQuery': {
        const right = findRelatedTable(relatedTables, step.otherQuery);
        if (right === undefined) {
          throw new QueryError(`related query "${step.otherQuery}" is not loaded.`, position);
        }
        table = appendQueryTables(table, right);
        break;
      }
    }
  });

  return table;
}

function findRelatedTable(
  relatedTables: ReadonlyMap<string, QueryTable> | undefined,
  name: string,
): QueryTable | undefined {
  if (relatedTables === undefined) return undefined;
  const direct = relatedTables.get(name) ?? relatedTables.get(name.toLocaleLowerCase());
  if (direct !== undefined) return direct;
  const target = name.toLocaleLowerCase();
  for (const [key, value] of relatedTables) {
    if (key.toLocaleLowerCase() === target) return value;
  }
  return undefined;
}

/** Merges (left or inner joins) two query tables on matching key columns. */
export function mergeQueryTables(
  left: QueryTable,
  right: QueryTable,
  options: { leftKey: string; rightKey: string; joinKind: 'left' | 'inner'; selectColumns?: readonly string[] },
): QueryTable {
  const leftKeyIdx = left.columns.indexOf(options.leftKey);
  const rightKeyIdx = right.columns.indexOf(options.rightKey);
  if (leftKeyIdx < 0) throw new QueryError(`Unknown column "${options.leftKey}".`);
  if (rightKeyIdx < 0) throw new QueryError(`Unknown column "${options.rightKey}".`);
  const rightCols =
    options.selectColumns !== undefined && options.selectColumns.length > 0
      ? options.selectColumns.map((c) => {
          const idx = right.columns.indexOf(c);
          if (idx < 0) throw new QueryError(`Unknown column "${c}".`);
          return { name: c, idx };
        })
      : right.columns
          .map((name, idx) => ({ name, idx }))
          .filter((c) => c.idx !== rightKeyIdx);

  const rightIndex = new Map<string, QueryValue[][]>();
  for (const row of right.rows) {
    const k = textOf(row[rightKeyIdx] ?? null).toLocaleLowerCase();
    const list = rightIndex.get(k);
    if (list === undefined) rightIndex.set(k, [row]);
    else list.push(row);
  }

  const outCols = uniqueQueryColumnNames([...left.columns, ...rightCols.map((c) => c.name)]);
  const outRows: QueryValue[][] = [];
  for (const lRow of left.rows) {
    const k = textOf(lRow[leftKeyIdx] ?? null).toLocaleLowerCase();
    const matches = rightIndex.get(k);
    if (matches !== undefined && matches.length > 0) {
      for (const rRow of matches) {
        outRows.push([...lRow, ...rightCols.map((c) => rRow[c.idx] ?? null)]);
      }
    } else if (options.joinKind === 'left') {
      outRows.push([...lRow, ...rightCols.map(() => null)]);
    }
  }
  return { columns: outCols, rows: outRows };
}

/** Appends rows of `bottom` onto `top`, aligning columns by name and adding any new columns. */
export function appendQueryTables(top: QueryTable, bottom: QueryTable): QueryTable {
  const columns = [...top.columns];
  for (const col of bottom.columns) {
    if (!columns.includes(col)) columns.push(col);
  }
  const mapRow = (srcCols: readonly string[], row: readonly QueryValue[]): QueryValue[] =>
    columns.map((col) => {
      const idx = srcCols.indexOf(col);
      return idx < 0 ? null : (row[idx] ?? null);
    });
  return {
    columns,
    rows: [
      ...top.rows.map((r) => mapRow(top.columns, r)),
      ...bottom.rows.map((r) => mapRow(bottom.columns, r)),
    ],
  };
}

function aggregateQueryColumn(
  rows: readonly (readonly QueryValue[])[],
  colIdx: number,
  op: 'sum' | 'count' | 'avg' | 'min' | 'max',
): QueryValue {
  if (op === 'count') {
    return rows.filter((r) => r[colIdx] !== null && r[colIdx] !== undefined && r[colIdx] !== '').length;
  }
  const nums = rows
    .map((r) => r[colIdx])
    .filter((v): v is number => typeof v === 'number' && Number.isFinite(v));
  if (nums.length === 0) return null;
  if (op === 'sum') return nums.reduce((a, b) => a + b, 0);
  if (op === 'avg') return nums.reduce((a, b) => a + b, 0) / nums.length;
  if (op === 'min') return Math.min(...nums);
  return Math.max(...nums);
}

/** Safe expression evaluator for `addColumn`: supports UPPER/LOWER/TRIM/CONCAT and binary + - * /. */
function evaluateColumnExpression(
  expression: string,
  columns: readonly string[],
  row: readonly QueryValue[],
): QueryValue {
  const expr = expression.trim();
  const resolveAtom = (token: string): QueryValue => {
    const t = token.trim();
    if ((t.startsWith('"') && t.endsWith('"')) || (t.startsWith("'") && t.endsWith("'"))) {
      return t.slice(1, -1);
    }
    if (PLAIN_NUMBER.test(t)) return Number(t);
    const unbracketed = t.startsWith('[') && t.endsWith(']') ? t.slice(1, -1) : t;
    const idx = columns.findIndex((c) => c.toLocaleLowerCase() === unbracketed.toLocaleLowerCase());
    if (idx >= 0) return row[idx] ?? null;
    return t;
  };

  const fnMatch = /^(UPPER|LOWER|TRIM|LEN|CONCAT)\((.*)\)$/i.exec(expr);
  if (fnMatch !== null) {
    const fn = fnMatch[1]!.toUpperCase();
    const rawArgs = splitTopArgs(fnMatch[2]!);
    const vals = rawArgs.map((a) => resolveAtom(a));
    if (fn === 'UPPER') return textOf(vals[0] ?? null).toLocaleUpperCase();
    if (fn === 'LOWER') return textOf(vals[0] ?? null).toLocaleLowerCase();
    if (fn === 'TRIM') return textOf(vals[0] ?? null).trim();
    if (fn === 'LEN') return textOf(vals[0] ?? null).length;
    if (fn === 'CONCAT') return vals.map((v) => textOf(v)).join('');
  }

  // Binary arithmetic or string concatenation `A + B`, `A * 1.2`, `A - B`, `A / B`
  const binMatch = /^(.+?)\s*([+\-*/&])\s*(.+)$/.exec(expr);
  if (binMatch !== null) {
    const left = resolveAtom(binMatch[1]!);
    const op = binMatch[2]!;
    const right = resolveAtom(binMatch[3]!);
    if (op === '&') return `${textOf(left)}${textOf(right)}`;
    const ln = typeof left === 'number' ? left : Number(left);
    const rn = typeof right === 'number' ? right : Number(right);
    if (Number.isFinite(ln) && Number.isFinite(rn)) {
      if (op === '+') return ln + rn;
      if (op === '-') return ln - rn;
      if (op === '*') return ln * rn;
      if (op === '/') return rn === 0 ? null : ln / rn;
    }
    if (op === '+') return `${textOf(left)}${textOf(right)}`;
  }

  return resolveAtom(expr);
}

function splitTopArgs(text: string): string[] {
  const out: string[] = [];
  let current = '';
  let quote: string | undefined;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i]!;
    if (quote !== undefined) {
      current += ch;
      if (ch === quote) quote = undefined;
    } else if (ch === '"' || ch === "'") {
      quote = ch;
      current += ch;
    } else if (ch === ',') {
      out.push(current.trim());
      current = '';
    } else {
      current += ch;
    }
  }
  if (current.trim() !== '') out.push(current.trim());
  return out;
}

/**
 * Writes a table into a worksheet.
 *
 * What the previous load wrote and this one does not reach is cleared; cells the
 * load overwrites keep their style. Nothing outside the previous and the new
 * range is touched.
 *
 * @param workbook Workbook to edit.
 * @param query Query being loaded; its `loaded` record is updated.
 * @param table Result to write.
 * @param options When the data was read, as the host states it.
 * @returns What was written.
 * @throws QueryError when the table is empty of columns or does not fit the worksheet.
 */
export function loadQueryTable(
  workbook: WorkbookModel,
  query: QueryModel,
  table: QueryTable,
  options: { refreshedAt?: string } = {},
): QueryLoadedModel {
  if (table.columns.length === 0) throw new QueryError('the result has no columns.');
  const anchor = parseCellKey(query.load.anchor ?? 'A1');
  if (anchor === undefined) throw new QueryError(`"${query.load.anchor}" is not a cell address.`);
  const header = query.load.header !== false;
  const height = table.rows.length + (header ? 1 : 0);
  if (anchor.row + height > ROW_COUNT || anchor.col + table.columns.length > COLUMN_COUNT) {
    throw new QueryError('the result does not fit in the worksheet.');
  }

  const sheet: SheetModel = sheetByName(workbook, query.load.sheet) ?? addSheet(workbook, query.load.sheet);

  const written: CellRange | undefined =
    height === 0
      ? undefined
      : normalizeRange({
          start: anchor,
          end: { row: anchor.row + height - 1, col: anchor.col + table.columns.length - 1 },
        });

  const inside = (row: number, col: number): boolean =>
    written !== undefined &&
    row >= written.start.row &&
    row <= written.end.row &&
    col >= written.start.col &&
    col <= written.end.col;

  // What the last load wrote and this one does not cover.
  const before = query.loaded;
  if (before !== undefined && before.sheet.toLocaleLowerCase() === sheet.name.toLocaleLowerCase()) {
    const oldRange = parseRange(before.range);
    if (oldRange !== undefined) {
      for (const key of [...sheet.cells.keys()]) {
        const ref = parseCellKey(key);
        if (ref === undefined) continue;
        const wasWritten =
          ref.row >= oldRange.start.row && ref.row <= oldRange.end.row && ref.col >= oldRange.start.col && ref.col <= oldRange.end.col;
        if (wasWritten && !inside(ref.row, ref.col)) sheet.cells.delete(key);
      }
    }
  }

  const put = (row: number, col: number, value: QueryValue): void => {
    const key = toCellKey({ row, col });
    const style = sheet.cells.get(key)?.s;
    const cell: CellModel | undefined = value === null || value === '' ? undefined : toCellModel(value, style === undefined ? {} : { s: style });
    if (cell !== undefined) {
      sheet.cells.set(key, cell);
    } else if (style !== undefined) {
      sheet.cells.set(key, { t: 'z', s: style });
    } else {
      sheet.cells.delete(key);
    }
  };

  let row = anchor.row;
  if (header) {
    table.columns.forEach((name, offset) => put(row, anchor.col + offset, name));
    row += 1;
  }
  for (const values of table.rows) {
    table.columns.forEach((_, offset) => put(row, anchor.col + offset, values[offset] ?? null));
    row += 1;
  }

  const loaded: QueryLoadedModel = {
    sheet: sheet.name,
    range: written === undefined ? '' : formatRangeA1(written),
    ...(options.refreshedAt === undefined ? {} : { refreshedAt: options.refreshedAt }),
  };
  query.loaded = loaded;
  return loaded;
}

/**
 * Reads the cells a query last wrote back as a table, for a preview or a check.
 *
 * @param workbook Workbook to read.
 * @param query Query whose output to read.
 * @returns The table, or `undefined` when nothing was loaded or the sheet is gone.
 */
export function readLoadedTable(workbook: WorkbookModel, query: QueryModel): QueryTable | undefined {
  const loaded = query.loaded;
  if (loaded === undefined) return undefined;
  const sheet = sheetByName(workbook, loaded.sheet);
  if (sheet === undefined) return undefined;
  if (loaded.range === '') return { columns: [], rows: [] };
  const range = parseRange(loaded.range);
  if (range === undefined) return undefined;
  const header = query.load.header !== false;
  const grid: QueryValue[][] = [];
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    const values: QueryValue[] = [];
    for (let col = range.start.col; col <= range.end.col; col += 1) {
      const cell = sheet.cells.get(toCellKey({ row, col }));
      values.push(cell?.v === undefined ? null : cell.v);
    }
    grid.push(values);
  }
  const columns = header
    ? (grid.shift() ?? []).map((value) => textOf(value))
    : Array.from({ length: range.end.col - range.start.col + 1 }, (_, index) => `Column${index + 1}`);
  return { columns, rows: grid };
}
