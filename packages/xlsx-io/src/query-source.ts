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
  normalizeRange,
  parseRange,
  toCellKey,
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
        : extension === 'html' || extension === 'htm'
          ? 'html'
          : undefined;
  const format = overrides.format ?? guessed;
  if (format === undefined) {
    throw new QueryError(`Cannot tell whether "${location}" is CSV, JSON or HTML; state the format.`);
  }
  return { ...overrides, kind, location, format };
}

/**
 * Steps into a JSON value along a dotted path.
 *
 * @param root Parsed JSON.
 * @param path Path such as `data.items`, `results[0].rows` or `$.items`.
 * @returns The value found.
 * @throws QueryError when the path is malformed or leads nowhere.
 */
function followPath(root: unknown, path: string): unknown {
  const segments: (string | number)[] = [];
  let text = path.trim();
  if (text.startsWith('$')) {
    if (text === '$') return root;
    if (text.startsWith('$.')) {
      text = text.slice(2);
      if (text === '' || text.startsWith('.') || text.startsWith('[')) {
        throw new QueryError(`The JSON path "${path}" is not valid.`);
      }
    } else if (text.startsWith('$[')) {
      text = text.slice(1);
    } else {
      throw new QueryError(`The JSON path "${path}" is not valid.`);
    }
  }
  if (text === '') return root;

  let position = 0;
  const indexPattern = /\[(\d+)\]/y;
  const propertyPattern = /[^.[\]]+/y;
  while (position < text.length) {
    if (text[position] === '[') {
      indexPattern.lastIndex = position;
      const match = indexPattern.exec(text);
      if (match === null) throw new QueryError(`The JSON path "${path}" is not valid.`);
      segments.push(Number(match[1]));
      position = indexPattern.lastIndex;
    } else {
      propertyPattern.lastIndex = position;
      const match = propertyPattern.exec(text);
      if (match === null) throw new QueryError(`The JSON path "${path}" is not valid.`);
      segments.push(match[0]);
      position = propertyPattern.lastIndex;
    }

    if (position < text.length) {
      if (text[position] === '.') {
        position += 1;
        if (position >= text.length || text[position] === '.' || text[position] === '[') {
          throw new QueryError(`The JSON path "${path}" is not valid.`);
        }
      } else if (text[position] !== '[') {
        throw new QueryError(`The JSON path "${path}" is not valid.`);
      }
    }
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

/** Strips `<script>` and `<style>` blocks linearly without regex backtracking. */
function stripHtmlBlocks(html: string, tagName: 'script' | 'style'): string {
  const lower = html.toLowerCase();
  const openToken = `<${tagName}`;
  const closeToken = `</${tagName}>`;
  let out = '';
  let cursor = 0;
  while (cursor < html.length) {
    const start = lower.indexOf(openToken, cursor);
    if (start < 0) {
      out += html.slice(cursor);
      break;
    }
    const nextChar = lower.charCodeAt(start + openToken.length);
    if (nextChar !== 62 && nextChar !== 32 && nextChar !== 9 && nextChar !== 10 && nextChar !== 13 && nextChar !== 47) {
      out += html.slice(cursor, start + openToken.length);
      cursor = start + openToken.length;
      continue;
    }
    out += html.slice(cursor, start);
    const end = lower.indexOf(closeToken, start + openToken.length);
    if (end < 0) break;
    cursor = end + closeToken.length;
  }
  return out;
}

/** Decodes common HTML entities and strips HTML tags from cell markup. */
function htmlCellText(markup: string): string {
  // Strip tags linearly.
  let plain = '';
  let inTag = false;
  for (let i = 0; i < markup.length; i += 1) {
    const ch = markup[i]!;
    if (ch === '<') {
      inTag = true;
    } else if (ch === '>') {
      inTag = false;
    } else if (!inTag) {
      plain += ch;
    }
  }
  return plain
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) => {
      const code = Number.parseInt(hex, 16);
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '';
    })
    .replace(/&#(\d+);/g, (_, dec: string) => {
      const code = Number.parseInt(dec, 10);
      return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : '';
    })
    .replace(/\s+/g, ' ')
    .trim();
}

/** Converts an extracted HTML cell string to a typed {@link QueryValue}. */
function coerceHtmlValue(raw: string): QueryValue {
  if (raw === '') return null;
  const lower = raw.toLowerCase();
  if (lower === 'true') return true;
  if (lower === 'false') return false;
  if (/^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(raw)) {
    const num = Number(raw);
    if (Number.isFinite(num)) return num;
  }
  return raw;
}

/** Extracts top-level `<table>...</table>` inner bodies from an HTML string. */
function extractHtmlTableBodies(html: string): string[] {
  const cleaned = stripHtmlBlocks(stripHtmlBlocks(html, 'script'), 'style');
  const lower = cleaned.toLowerCase();
  const bodies: string[] = [];
  let cursor = 0;

  while (cursor < cleaned.length) {
    const open = lower.indexOf('<table', cursor);
    if (open < 0) break;
    const afterOpen = lower.charCodeAt(open + 6);
    if (afterOpen !== 62 && afterOpen !== 32 && afterOpen !== 9 && afterOpen !== 10 && afterOpen !== 13) {
      cursor = open + 6;
      continue;
    }
    const openEnd = cleaned.indexOf('>', open + 6);
    if (openEnd < 0) break;

    let depth = 1;
    let scan = openEnd + 1;
    let closeStart = -1;
    while (scan < cleaned.length && depth > 0) {
      const nextOpen = lower.indexOf('<table', scan);
      const nextClose = lower.indexOf('</table', scan);
      if (nextClose < 0) break;
      if (nextOpen >= 0 && nextOpen < nextClose) {
        const ch = lower.charCodeAt(nextOpen + 6);
        if (ch === 62 || ch === 32 || ch === 9 || ch === 10 || ch === 13) depth += 1;
        scan = nextOpen + 6;
      } else {
        depth -= 1;
        if (depth === 0) {
          closeStart = nextClose;
          break;
        }
        scan = nextClose + 7;
      }
    }
    if (closeStart < 0) break;
    bodies.push(cleaned.slice(openEnd + 1, closeStart));
    const closeEnd = cleaned.indexOf('>', closeStart + 7);
    cursor = closeEnd < 0 ? cleaned.length : closeEnd + 1;
  }

  return bodies;
}

/** Extracts cell texts from one HTML `<table>` body. */
function parseHtmlRows(tableBody: string): string[][] {
  const lower = tableBody.toLowerCase();
  const rows: string[][] = [];
  let cursor = 0;

  while (cursor < tableBody.length) {
    const trStart = lower.indexOf('<tr', cursor);
    if (trStart < 0) break;
    const trNext = lower.charCodeAt(trStart + 3);
    if (trNext !== 62 && trNext !== 32 && trNext !== 9 && trNext !== 10 && trNext !== 13) {
      cursor = trStart + 3;
      continue;
    }
    const trOpenEnd = tableBody.indexOf('>', trStart + 3);
    if (trOpenEnd < 0) break;
    const trClose = lower.indexOf('</tr>', trOpenEnd + 1);
    const nextTr = lower.indexOf('<tr', trOpenEnd + 1);
    const rowEnd = trClose >= 0 && (nextTr < 0 || trClose < nextTr) ? trClose : nextTr >= 0 ? nextTr : tableBody.length;
    const rowHtml = tableBody.slice(trOpenEnd + 1, rowEnd);
    const rowLower = rowHtml.toLowerCase();

    const cells: string[] = [];
    let cellPos = 0;
    while (cellPos < rowHtml.length) {
      const tdPos = rowLower.indexOf('<td', cellPos);
      const thPos = rowLower.indexOf('<th', cellPos);
      let start = -1;
      let tag: 'td' | 'th' = 'td';
      if (tdPos >= 0 && (thPos < 0 || tdPos < thPos)) {
        start = tdPos;
        tag = 'td';
      } else if (thPos >= 0) {
        start = thPos;
        tag = 'th';
      }
      if (start < 0) break;
      const ch = rowLower.charCodeAt(start + 3);
      if (ch !== 62 && ch !== 32 && ch !== 9 && ch !== 10 && ch !== 13) {
        cellPos = start + 3;
        continue;
      }
      const openEnd = rowHtml.indexOf('>', start + 3);
      if (openEnd < 0) break;
      const closeTag = `</${tag}>`;
      const closeIdx = rowLower.indexOf(closeTag, openEnd + 1);
      const cellEnd = closeIdx >= 0 ? closeIdx : rowHtml.length;
      cells.push(htmlCellText(rowHtml.slice(openEnd + 1, cellEnd)));
      cellPos = closeIdx >= 0 ? closeIdx + closeTag.length : rowHtml.length;
    }

    if (cells.length > 0) rows.push(cells);
    cursor = trClose >= 0 && rowEnd === trClose ? trClose + 5 : rowEnd;
  }

  return rows;
}

/**
 * Parses an HTML document into a {@link QueryTable} from one of its `<table>` elements.
 *
 * @param html Raw HTML text.
 * @param options Table index (0-based, or `path` as numeric index) and whether row 0 is headers.
 * @returns Parsed table.
 * @throws QueryError when no `<table>` is found.
 */
export function htmlToTable(
  html: string,
  options: { headers?: boolean; tableIndex?: number; path?: string } = {},
): QueryTable {
  const bodies = extractHtmlTableBodies(html);
  if (bodies.length === 0) {
    throw new QueryError('No HTML <table> element was found in the source.');
  }
  const requested =
    options.tableIndex !== undefined
      ? options.tableIndex
      : options.path !== undefined && /^\d+$/.test(options.path.trim())
        ? Number.parseInt(options.path.trim(), 10)
        : 0;
  const tableBody = bodies[requested];
  if (tableBody === undefined) {
    throw new QueryError(`HTML table index ${String(requested)} does not exist (${String(bodies.length)} found).`);
  }
  const rawRows = parseHtmlRows(tableBody);
  if (rawRows.length === 0) return { columns: [], rows: [] };
  const width = rawRows.reduce((max, row) => Math.max(max, row.length), 0);
  const headed = options.headers !== false;
  const headerTexts = headed ? rawRows[0]! : [];
  const columns = uniqueQueryColumnNames(Array.from({ length: width }, (_, index) => headerTexts[index] ?? ''));
  const dataRows = (headed ? rawRows.slice(1) : rawRows).map((row) =>
    columns.map((_, index) => coerceHtmlValue(row[index] ?? '')),
  );
  return { columns, rows: dataRows };
}

/**
 * Reads a previously loaded query table back from its worksheet range so
 * `mergeQuery` and `appendQuery` steps can reference sibling queries.
 */
function readLoadedTables(workbook: WorkbookModel, excludeName: string): Map<string, QueryTable> {
  const map = new Map<string, QueryTable>();
  const skip = excludeName.toLocaleLowerCase();
  for (const query of listQueries(workbook)) {
    if (query.name.toLocaleLowerCase() === skip || query.loaded === undefined) continue;
    const sheet = workbook.sheets.find((s) => s.name === query.loaded!.sheet);
    const parsed = parseRange(query.loaded.range);
    if (sheet === undefined || parsed === undefined) continue;
    const bounds = normalizeRange(parsed);
    const width = bounds.end.col - bounds.start.col + 1;
    if (width <= 0) continue;

    const headerCells: string[] = [];
    for (let c = bounds.start.col; c <= bounds.end.col; c += 1) {
      const cell = sheet.cells.get(toCellKey({ row: bounds.start.row, col: c }));
      headerCells.push(cell?.v === undefined || cell.v === null ? '' : String(cell.v));
    }
    const columns = uniqueQueryColumnNames(headerCells);
    const rows: QueryValue[][] = [];
    for (let r = bounds.start.row + 1; r <= bounds.end.row; r += 1) {
      const row: QueryValue[] = [];
      for (let c = bounds.start.col; c <= bounds.end.col; c += 1) {
        const cell = sheet.cells.get(toCellKey({ row: r, col: c }));
        if (cell === undefined || cell.v === undefined || cell.v === null) {
          row.push(null);
        } else if (typeof cell.v === 'number' || typeof cell.v === 'boolean' || typeof cell.v === 'string') {
          row.push(cell.v);
        } else {
          row.push(String(cell.v));
        }
      }
      rows.push(row);
    }
    map.set(query.name.toLocaleLowerCase(), { columns, rows });
  }
  return map;
}

/**
 * Parses the text a source returned.
 *
 * @param source Source definition.
 * @param text What the host read.
 * @returns The table, before any step.
 */
export function parseSourceText(source: QuerySourceModel, text: string): QueryTable {
  if (source.format === 'json') {
    return jsonToTable(text, {
      ...(source.path === undefined ? {} : { path: source.path }),
      ...(source.headers === undefined ? {} : { headers: source.headers }),
    });
  }
  if (source.format === 'html') {
    return htmlToTable(text, {
      ...(source.path === undefined ? {} : { path: source.path }),
      ...(source.headers === undefined ? {} : { headers: source.headers }),
    });
  }
  return csvToTable(text, {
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
 * @param relatedTables Optional tables from sibling queries for `mergeQuery`/`appendQuery`.
 * @returns The table the steps produce.
 * @throws QueryError when reading, parsing or a step fails.
 */
export async function runQuery(
  query: QueryModel,
  host: QueryHost,
  relatedTables?: ReadonlyMap<string, QueryTable>,
): Promise<QueryTable> {
  const text = await readSource(query, host);
  return applyQuerySteps(parseSourceText(query.source, text), query.steps, relatedTables);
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
    const relatedTables = readLoadedTables(workbook, query.name);
    const table = await runQuery(query, host, relatedTables);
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
  /** Allow loopback, link-local, and private network hosts; `false` by default (SSRF protection). */
  allowPrivateHosts?: boolean;
  /** Maximum HTTP redirects to follow; `5` by default. */
  maxRedirects?: number;
}

/** HTTP status codes that carry a `Location` redirect target. */
const REDIRECT_STATUSES = new Set([301, 302, 303, 307, 308]);

/** Default maximum number of redirects followed by {@link createWebFetcher}. */
const DEFAULT_MAX_REDIRECTS = 5;

/**
 * Parses a dotted IPv4 address (including defensive octal/hex/single-integer forms).
 *
 * @param host Lowercase hostname without brackets or trailing dot.
 * @returns Four octets `0..255`, or `undefined` when not an IPv4 literal.
 */
function parseIpv4Octets(host: string): [number, number, number, number] | undefined {
  const parts = host.split('.');
  if (parts.length < 1 || parts.length > 4) return undefined;
  const nums: number[] = [];
  for (const part of parts) {
    if (part === '') return undefined;
    let value: number;
    if (/^0x[0-9a-f]+$/i.test(part)) {
      value = Number.parseInt(part.slice(2), 16);
    } else if (/^0[0-7]+$/.test(part)) {
      value = Number.parseInt(part, 8);
    } else if (/^\d+$/.test(part)) {
      value = Number.parseInt(part, 10);
    } else {
      return undefined;
    }
    if (!Number.isSafeInteger(value) || value < 0) return undefined;
    nums.push(value);
  }
  const last = nums[nums.length - 1]!;
  const maxLast = 256 ** (5 - nums.length) - 1;
  if (last > maxLast) return undefined;
  for (let i = 0; i < nums.length - 1; i += 1) {
    if (nums[i]! > 255) return undefined;
  }
  let ip = last;
  for (let i = 0; i < nums.length - 1; i += 1) {
    ip += nums[i]! * 256 ** (3 - i);
  }
  return [(ip >>> 24) & 0xff, (ip >>> 16) & 0xff, (ip >>> 8) & 0xff, ip & 0xff];
}

/**
 * Reports whether an IPv4 address belongs to a loopback, private, link-local,
 * CGNAT, multicast or reserved range.
 *
 * @param a First octet.
 * @param b Second octet.
 * @param c Third octet.
 * @param d Fourth octet.
 * @returns `true` when the address is not publicly routable.
 */
function isPrivateIpv4(a: number, b: number, c: number, _d: number): boolean {
  if (a === 0 || a === 10 || a === 127) return true;
  if (a === 100 && b >= 64 && b <= 127) return true; // CGNAT 100.64.0.0/10
  if (a === 169 && b === 254) return true; // Link-local / cloud metadata
  if (a === 172 && b >= 16 && b <= 31) return true; // RFC 1918
  if (a === 192 && b === 168) return true; // RFC 1918
  if (a === 192 && b === 0 && c === 0) return true; // IETF protocol assignments
  if (a === 198 && (b === 18 || b === 19)) return true; // Benchmark testing
  if (a >= 224) return true; // Multicast & reserved
  return false;
}

/**
 * Parses an IPv6 literal (with optional `%zone` and embedded dotted IPv4 tail)
 * into eight 16-bit groups.
 *
 * @param raw IPv6 literal without surrounding brackets.
 * @returns Eight 16-bit numbers, or `undefined` if invalid.
 */
function parseIpv6Groups(raw: string): number[] | undefined {
  const zoneIndex = raw.indexOf('%');
  const address = (zoneIndex >= 0 ? raw.slice(0, zoneIndex) : raw).toLowerCase();
  if (address === '') return undefined;

  const doubleColon = address.indexOf('::');
  if (doubleColon >= 0 && address.indexOf('::', doubleColon + 2) >= 0) return undefined;

  const parseHalf = (segment: string, allowIpv4Tail: boolean): number[] | undefined => {
    if (segment === '') return [];
    const tokens = segment.split(':');
    const out: number[] = [];
    for (let i = 0; i < tokens.length; i += 1) {
      const token = tokens[i]!;
      if (allowIpv4Tail && i === tokens.length - 1 && token.includes('.')) {
        const octets = parseIpv4Octets(token);
        if (octets === undefined) return undefined;
        out.push((octets[0] << 8) | octets[1], (octets[2] << 8) | octets[3]);
        continue;
      }
      if (!/^[0-9a-f]{1,4}$/.test(token)) return undefined;
      out.push(Number.parseInt(token, 16));
    }
    return out;
  };

  if (doubleColon < 0) {
    const groups = parseHalf(address, true);
    return groups !== undefined && groups.length === 8 ? groups : undefined;
  }

  const head = parseHalf(address.slice(0, doubleColon), false);
  const tail = parseHalf(address.slice(doubleColon + 2), true);
  if (head === undefined || tail === undefined) return undefined;
  const missing = 8 - head.length - tail.length;
  if (missing < 1) return undefined;
  return [...head, ...Array.from({ length: missing }, () => 0), ...tail];
}

/**
 * Reports whether an IPv6 address (eight 16-bit groups) is non-public.
 *
 * @param g Eight 16-bit groups.
 * @returns `true` when loopback, unspecified, ULA, link-local, multicast or mapped private IPv4.
 */
function isPrivateIpv6(g: readonly number[]): boolean {
  const allZeroPrefix = g[0] === 0 && g[1] === 0 && g[2] === 0 && g[3] === 0 && g[4] === 0;
  // `::` (unspecified) and `::1` (loopback)
  if (allZeroPrefix && g[5] === 0 && g[6] === 0 && (g[7] === 0 || g[7] === 1)) return true;
  // IPv4-mapped `::ffff:0:0/96` and IPv4-compatible `::/96`
  if (allZeroPrefix && (g[5] === 0xffff || g[5] === 0)) {
    return isPrivateIpv4(g[6]! >>> 8, g[6]! & 0xff, g[7]! >>> 8, g[7]! & 0xff);
  }
  // NAT64 well-known prefix `64:ff9b::/96`
  if (g[0] === 0x0064 && g[1] === 0xff9b && g[2] === 0 && g[3] === 0 && g[4] === 0 && g[5] === 0) {
    return isPrivateIpv4(g[6]! >>> 8, g[6]! & 0xff, g[7]! >>> 8, g[7]! & 0xff);
  }
  // Unique Local `fc00::/7`
  if ((g[0]! & 0xfe00) === 0xfc00) return true;
  // Link-local `fe80::/10` and deprecated site-local `fec0::/10`
  if ((g[0]! & 0xffc0) === 0xfe80 || (g[0]! & 0xffc0) === 0xfec0) return true;
  // Multicast `ff00::/8`
  if ((g[0]! & 0xff00) === 0xff00) return true;
  return false;
}

/**
 * Reports whether a URL hostname targets a local, loopback, link-local or private host.
 *
 * @param hostname `URL.hostname`.
 * @returns `true` when the host must be blocked unless `allowPrivateHosts` is set.
 */
function isPrivateOrLocalHost(hostname: string): boolean {
  const bracketed = hostname.startsWith('[') && hostname.endsWith(']');
  const bare = bracketed ? hostname.slice(1, -1) : hostname;
  if (bracketed || bare.includes(':')) {
    const groups = parseIpv6Groups(bare);
    return groups === undefined ? true : isPrivateIpv6(groups);
  }
  const normalized = bare.toLowerCase().replace(/\.+$/, '');
  if (normalized === '') return true;
  if (
    normalized === 'localhost' ||
    normalized.endsWith('.localhost') ||
    normalized === 'local' ||
    normalized.endsWith('.local') ||
    normalized === 'internal' ||
    normalized.endsWith('.internal')
  ) {
    return true;
  }
  const octets = parseIpv4Octets(normalized);
  if (octets !== undefined) return isPrivateIpv4(octets[0], octets[1], octets[2], octets[3]);
  return false;
}

/**
 * Validates a target URL against the fetcher's scheme, credential and SSRF policy.
 *
 * @param raw URL or redirect `Location`.
 * @param allowPrivateHosts Whether private/local hosts are allowed.
 * @param base Base URL for relative redirect targets.
 * @returns Validated URL.
 */
function validateWebAddress(raw: string, allowPrivateHosts: boolean, base?: URL): URL {
  let address: URL;
  try {
    address = base === undefined ? new URL(raw) : new URL(raw, base);
  } catch {
    throw new Error('not a valid address');
  }
  if (address.protocol !== 'http:' && address.protocol !== 'https:') {
    throw new Error('only http and https addresses can be fetched');
  }
  if (address.username !== '' || address.password !== '') {
    throw new Error('an address with a user name or password is refused');
  }
  if (!allowPrivateHosts && isPrivateOrLocalHost(address.hostname)) {
    throw new Error('private or local network addresses are refused');
  }
  return address;
}

/**
 * Builds the `fetchText` of a host from a `fetch`.
 *
 * Only public `http:` and `https:` addresses without embedded credentials are
 * fetched by default, every redirect hop is revalidated against the same policy,
 * cookies/credentials are omitted, a non-success status is an error rather than
 * a page of error text, and the body is capped whether streamed or buffered.
 *
 * @param options The `fetch` to use, a size cap, a timeout, and SSRF policy.
 * @returns A function a {@link QueryHost} can use as `fetchText`.
 */
export function createWebFetcher(options: WebFetcherOptions = {}): (url: string) => Promise<string> {
  const limit = options.maxCharacters ?? DEFAULT_MAX_WEB_CHARACTERS;
  const timeout = options.timeoutMs ?? DEFAULT_WEB_TIMEOUT_MS;
  const allowPrivateHosts = options.allowPrivateHosts === true;
  const maxRedirects = options.maxRedirects ?? DEFAULT_MAX_REDIRECTS;

  return async (url: string): Promise<string> => {
    let current = validateWebAddress(url, allowPrivateHosts);

    const fetchFunction = options.fetch ?? globalThis.fetch;
    if (typeof fetchFunction !== 'function') throw new Error('no fetch is available');

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeout);
    try {
      let response: Response;
      for (let redirects = 0; ; redirects += 1) {
        response = await fetchFunction(current.href, {
          signal: controller.signal,
          redirect: 'manual',
          credentials: 'omit',
          headers: { accept: 'text/csv, application/json, text/plain, */*' },
        });
        if (!REDIRECT_STATUSES.has(response.status)) break;
        const location = response.headers.get('location');
        if (location === null || location.trim() === '') {
          throw new Error(`the server answered ${response.status}`);
        }
        if (redirects >= maxRedirects) {
          throw new Error('too many redirects');
        }
        await response.body?.cancel().catch(() => undefined);
        current = validateWebAddress(location, allowPrivateHosts, current);
      }

      if (!response.ok) throw new Error(`the server answered ${response.status}`);
      const body = response.body;
      if (body === null) {
        const text = await response.text();
        if (text.length > limit) throw new Error('the page is larger than the limit');
        return text;
      }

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
      text += decoder.decode();
      if (text.length > limit) throw new Error('the page is larger than the limit');
      return text;
    } catch (error) {
      if (controller.signal.aborted) throw new Error('the request timed out');
      throw error;
    } finally {
      clearTimeout(timer);
    }
  };
}
