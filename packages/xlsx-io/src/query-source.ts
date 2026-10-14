/**
 * Running a saved import: reading its source, parsing CSV or JSON, applying its
 * steps and loading the result into a worksheet.
 *
 * Like the external-link refresh, this module never reaches for the disk or the
 * network itself. A host says how to read a file and how to fetch a URL
 * ({@link QueryHost}); the isomorphic package stays free of Node built-ins, and
 * the application keeps the only say on what a document may open. The one
 * helper that does touch the network, {@link createWebFetcher}, is handed the
 * `fetch` it should use and caps what it accepts.
 *
 * A refresh is all or nothing: a source that cannot be read, a parse that fails
 * or a step that cannot run leaves the worksheet exactly as it was.
 */

import {
  QueryError,
  applyQuerySteps,
  getQuery,
  listQueries,
  loadQueryTable,
  uniqueQueryColumnNames,
  type QueryModel,
  type QuerySourceModel,
  type QueryTable,
  type QueryValue,
  type WorkbookModel,
} from '@cellforge/model';

import { csvToTable } from './csv.js';

/** What the host provides; either method may be missing when it cannot do that. */
export interface QueryHost {
  /** Reads a local file as text. The location is a path or a `file:///` URL, as the query stored it. */
  readText?(location: string): string | Promise<string>;
  /** Fetches a web page as text. */
  fetchText?(url: string): string | Promise<string>;
}

/** Outcome of refreshing one query. */
export interface QueryRefreshResult {
  /** Query name. */
  name: string;
  /** `refreshed`: the worksheet now holds the result. `failed`: nothing was written. */
  status: 'refreshed' | 'failed';
  /** Rows written, header excluded. */
  rows: number;
  /** Columns written. */
  columns: number;
  /** Where the result went, as `Sheet!A1:C10`. */
  range?: string;
  /** Why it failed. */
  error?: string;
}

/** Most text a web fetch accepts, in characters. */
export const DEFAULT_MAX_WEB_CHARACTERS = 32 * 1024 * 1024;

/** How long a web fetch may take. */
export const DEFAULT_WEB_TIMEOUT_MS = 30_000;

/** Deepest nesting JSON objects are flattened into `a.b.c` columns. */
const MAX_FLATTEN_DEPTH = 4;

/**
 * Describes a source from its location, guessing what can be guessed.
 *
 * @param location A path, `file:///` URL or `http(s)://` address.
 * @param overrides What to state rather than guess.
 * @returns A source definition.
 * @throws QueryError when the format is neither given nor evident from the extension.
 */
export function querySourceFor(location: string, overrides: Partial<QuerySourceModel> = {}): QuerySourceModel {
  const kind = overrides.kind ?? (/^https?:\/\//i.test(location) ? 'web' : 'file');
  const bare = location.split(/[?#]/)[0] ?? location;
  const extension = /\.([A-Za-z0-9]+)$/.exec(bare)?.[1]?.toLowerCase();
  const guessed =
    extension === 'json' || extension === 'jsonl' || extension === 'ndjson'
      ? 'json'
      : extension === 'csv' || extension === 'tsv' || extension === 'txt'
        ? 'csv'
        : undefined;
  const format = overrides.format ?? guessed;
  if (format === undefined) throw new QueryError(`Cannot tell whether "${location}" is CSV or JSON; state the format.`);
  return { ...overrides, kind, location, format };
}

/**
 * Steps into a JSON value along a dotted path.
 *
 * @param root Parsed JSON.
 * @param path Path such as `data.items`, `results[0].rows` or `$.items`.
 * @returns The value found.
 * @throws QueryError when the path leads nowhere.
 */
function followPath(root: unknown, path: string): unknown {
  const segments: (string | number)[] = [];
  const text = path.trim().replace(/^\$\.?/, '');
  const pattern = /([^.[\]]+)|\[(\d+)\]/g;
  for (let match = pattern.exec(text); match !== null; match = pattern.exec(text)) {
    segments.push(match[2] !== undefined ? Number(match[2]) : match[1]!);
  }
  let current = root;
  for (const segment of segments) {
    if (typeof segment === 'number') {
      if (!Array.isArray(current) || segment >= current.length) throw new QueryError(`The JSON path "${path}" has no element [${segment}].`);
      current = current[segment];
    } else {
      if (!isRecord(current) || !Object.prototype.hasOwnProperty.call(current, segment)) {
        throw new QueryError(`The JSON path "${path}" has no "${segment}".`);
      }
      current = current[segment];
    }
  }
  return current;
}

/**
 * Tells a JSON object from the other values.
 *
 * @param value Value to test.
 * @returns `true` for a non-null, non-array object.
 */
function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/**
 * Parses JSON text, accepting JSON Lines when the text is not one document.
 *
 * @param text File content.
 * @returns The parsed value; an array for JSON Lines.
 * @throws QueryError when the text is neither.
 */
function parseJsonText(text: string): unknown {
  const plain = text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
  try {
    return JSON.parse(plain);
  } catch (error) {
    const lines = plain.split(/\r?\n/).filter((line) => line.trim() !== '');
    if (lines.length > 1) {
      try {
        return lines.map((line) => JSON.parse(line) as unknown);
      } catch {
        // Not JSON Lines either: report the whole-document error below.
      }
    }
    throw new QueryError(`The text is not valid JSON (${error instanceof Error ? error.message : 'parse error'}).`);
  }
}

/**
 * Turns one JSON value into the cell it becomes.
 *
 * @param value A scalar, array or null.
 * @returns A table value; arrays are kept as their JSON text.
 */
function scalarOf(value: unknown): QueryValue {
  if (value === null || value === undefined) return null;
  if (typeof value === 'string' || typeof value === 'boolean') return value;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  return JSON.stringify(value);
}

/**
 * Flattens a record into `a.b` keys, depth-limited.
 *
 * @param record Record to flatten.
 * @param into Receives the entries, in order.
 * @param prefix Key prefix of the enclosing records.
 * @param depth How many levels deep the record already is.
 */
function flatten(record: Record<string, unknown>, into: Map<string, QueryValue>, prefix: string, depth: number): void {
  for (const key of Object.keys(record)) {
    const value = record[key];
    const name = prefix === '' ? key : `${prefix}.${key}`;
    if (isRecord(value) && depth < MAX_FLATTEN_DEPTH && Object.keys(value).length > 0) {
      flatten(value, into, name, depth + 1);
    } else {
      into.set(name, isRecord(value) ? JSON.stringify(value) : scalarOf(value));
    }
  }
}

/**
 * Reads JSON text as a table.
 *
 * Records (objects) become rows and their keys the columns, in the order first
 * met; nested objects are flattened into `a.b` columns and arrays kept as JSON
 * text. Arrays of arrays become rows too, the first naming the columns unless
 * `headers` is `false`. A top-level object holding exactly one array uses that
 * array; one holding several needs a `path`.
 *
 * @param text File content.
 * @param options Where the records are, and whether arrays of arrays start with names.
 * @returns The table.
 * @throws QueryError when the text is not JSON or the records cannot be found.
 */
export function jsonToTable(text: string, options: { path?: string; headers?: boolean } = {}): QueryTable {
  const document = parseJsonText(text);
  let root = options.path === undefined || options.path.trim() === '' ? document : followPath(document, options.path);

  if (isRecord(root) && (options.path === undefined || options.path.trim() === '')) {
    const holder: Record<string, unknown> = root;
    const arrays = Object.keys(holder).filter((key) => Array.isArray(holder[key]));
    if (arrays.length === 1) {
      root = holder[arrays[0]!];
    } else if (arrays.length > 1) {
      throw new QueryError(`The JSON holds several lists (${arrays.join(', ')}); state which one with a path.`);
    }
  }

  const records: unknown[] = Array.isArray(root) ? root : [root];
  if (records.length === 0) return { columns: [], rows: [] };

  if (records.every((record) => Array.isArray(record))) {
    const grid = records as unknown[][];
    const width = grid.reduce((max, row) => Math.max(max, row.length), 0);
    const headed = options.headers !== false;
    const names = headed ? (grid[0] ?? []).map((value) => (value === null || value === undefined ? '' : String(value))) : [];
    const columns = uniqueQueryColumnNames(Array.from({ length: width }, (_, index) => names[index] ?? ''));
    const rows = (headed ? grid.slice(1) : grid).map((row) => columns.map((_, index) => scalarOf(row[index])));
    return { columns, rows };
  }

  if (records.every((record) => isRecord(record))) {
    const flattened = (records as Record<string, unknown>[]).map((record) => {
      const entries = new Map<string, QueryValue>();
      flatten(record, entries, '', 1);
      return entries;
    });
    const columns: string[] = [];
    const known = new Set<string>();
    for (const entries of flattened) {
      for (const key of entries.keys()) {
        if (!known.has(key)) {
          known.add(key);
          columns.push(key);
        }
      }
    }
    return { columns, rows: flattened.map((entries) => columns.map((column) => entries.get(column) ?? null)) };
  }

  if (records.every((record) => !isRecord(record) && !Array.isArray(record))) {
    return { columns: ['Value'], rows: records.map((record) => [scalarOf(record)]) };
  }

  throw new QueryError('The JSON mixes records, lists and plain values; it has no single table shape.');
}

/**
 * Parses the text a source returned.
 *
 * @param source Source definition.
 * @param text What the host read.
 * @returns The table, before any step.
 */
export function parseSourceText(source: QuerySourceModel, text: string): QueryTable {
  return source.format === 'json'
    ? jsonToTable(text, {
        ...(source.path === undefined ? {} : { path: source.path }),
        ...(source.headers === undefined ? {} : { headers: source.headers }),
      })
    : csvToTable(text, {
        ...(source.delimiter === undefined ? {} : { delimiter: source.delimiter }),
        ...(source.headers === undefined ? {} : { headers: source.headers }),
      });
}

/**
 * Reads a query's source through the host.
 *
 * @param query Query to read.
 * @param host What the host can read.
 * @returns The text of the source.
 * @throws QueryError when the host cannot read it.
 */
async function readSource(query: QueryModel, host: QueryHost): Promise<string> {
  const { kind, location } = query.source;
  const read = kind === 'web' ? host.fetchText : host.readText;
  if (read === undefined) {
    throw new QueryError(kind === 'web' ? 'This application cannot fetch web pages.' : 'This application cannot read local files.');
  }
  try {
    const text = await (kind === 'web' ? host.fetchText!(location) : host.readText!(location));
    if (typeof text !== 'string') throw new Error('the host returned no text');
    return text;
  } catch (error) {
    if (error instanceof QueryError) throw error;
    throw new QueryError(`Cannot read "${location}": ${error instanceof Error ? error.message : String(error)}`);
  }
}

/**
 * Runs a query up to its result, without touching any workbook.
 *
 * @param query Query to run.
 * @param host What the host can read.
 * @returns The table the steps produce.
 * @throws QueryError when reading, parsing or a step fails.
 */
export async function runQuery(query: QueryModel, host: QueryHost): Promise<QueryTable> {
  const text = await readSource(query, host);
  return applyQuerySteps(parseSourceText(query.source, text), query.steps);
}

/**
 * Refreshes one query: runs it and loads the result into its worksheet.
 *
 * @param workbook Workbook owning the query.
 * @param name Query name.
 * @param host What the host can read.
 * @param options When the refresh happens, as the host states it.
 * @returns The outcome; a failure writes nothing.
 */
export async function refreshQuery(
  workbook: WorkbookModel,
  name: string,
  host: QueryHost,
  options: { refreshedAt?: string } = {},
): Promise<QueryRefreshResult> {
  const query = getQuery(workbook, name);
  if (query === undefined) return { name, status: 'failed', rows: 0, columns: 0, error: `There is no query named "${name}".` };
  try {
    const table = await runQuery(query, host);
    const loaded = loadQueryTable(workbook, query, table, options);
    return { name: query.name, status: 'refreshed', rows: table.rows.length, columns: table.columns.length, range: `${loaded.sheet}!${loaded.range}` };
  } catch (error) {
    return { name: query.name, status: 'failed', rows: 0, columns: 0, error: error instanceof Error ? error.message : String(error) };
  }
}

/**
 * Refreshes every query of a workbook, one after the other.
 *
 * @param workbook Workbook owning the queries.
 * @param host What the host can read.
 * @param options Queries to refresh (all by default) and the refresh time.
 * @returns One outcome per query.
 */
export async function refreshQueries(
  workbook: WorkbookModel,
  host: QueryHost,
  options: { only?: readonly string[]; refreshedAt?: string } = {},
): Promise<QueryRefreshResult[]> {
  const wanted = options.only?.map((name) => name.toLocaleLowerCase());
  const results: QueryRefreshResult[] = [];
  for (const query of listQueries(workbook)) {
    if (wanted !== undefined && !wanted.includes(query.name.toLocaleLowerCase())) continue;
    results.push(await refreshQuery(workbook, query.name, host, options.refreshedAt === undefined ? {} : { refreshedAt: options.refreshedAt }));
  }
  return results;
}

/** Options of {@link createWebFetcher}. */
export interface WebFetcherOptions {
  /** The `fetch` to use; the global one by default. */
  fetch?: typeof fetch;
  /** Most characters accepted. */
  maxCharacters?: number;
  /** Milliseconds before giving up. */
  timeoutMs?: number;
}

/**
 * Builds the `fetchText` of a host from a `fetch`.
 *
 * Only `http:` and `https:` addresses without embedded credentials are fetched,
 * a non-success status is an error rather than a page of error text, and the
 * body is read in pieces so an oversized one is abandoned instead of loaded.
 *
 * @param options The `fetch` to use, a size cap and a timeout.
 * @returns A function a {@link QueryHost} can use as `fetchText`.
 */
export function createWebFetcher(options: WebFetcherOptions = {}): (url: string) => Promise<string> {
  const limit = options.maxCharacters ?? DEFAULT_MAX_WEB_CHARACTERS;
  const timeout = options.timeoutMs ?? DEFAULT_WEB_TIMEOUT_MS;

  return async (url: string): Promise<string> => {
    let address: URL;
    try {
      address = new URL(url);
    } catch {
      throw new Error('not a valid address');
    }
    if (address.protocol !== 'http:' && address.protocol !== 'https:') throw new Error('only http and https addresses can be fetched');
    if (address.username !== '' || address.password !== '') throw new Error('an address with a user name or password is refused');

    const fetchFunction = options.fetch ?? globalThis.fetch;
    if (typeof fetchFunction !== 'function') throw new Error('no fetch is available');

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeout);
    try {
      const response = await fetchFunction(address.href, { signal: controller.signal, headers: { accept: 'text/csv, application/json, text/plain, */*' } });
      if (!response.ok) throw new Error(`the server answered ${response.status}`);
      const body = response.body;
      if (body === null) return await response.text();

      const reader = body.getReader();
      const decoder = new TextDecoder('utf-8');
      let text = '';
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        text += decoder.decode(value, { stream: true });
        if (text.length > limit) {
          await reader.cancel();
          throw new Error('the page is larger than the limit');
        }
      }
      return text + decoder.decode();
    } catch (error) {
      if (controller.signal.aborted) throw new Error('the request timed out');
      throw error;
    } finally {
      clearTimeout(timer);
    }
  };
}
