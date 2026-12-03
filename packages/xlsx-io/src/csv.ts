/**
 * CSV input and output.
 *
 * CSV is not a format but a family of dialects: the delimiter varies by locale,
 * quoting is optional, and Excel writes a `sep=` directive the RFC never
 * mentions. The reader therefore detects the delimiter instead of assuming one,
 * and the writer states the dialect it produces so the exported file opens the
 * same way everywhere.
 *
 * The model conversion is deliberately conservative: a field only becomes a
 * number or a boolean when its text is unambiguous, because a CSV carries no
 * types and guessing wrong is worse than keeping text.
 */

import {
  EXCEL_ERROR_VALUES,
  cellDisplayText,
  columnIndexToName,
  createEmptyWorkbook,
  getUsedRange,
  isValidSheetName,
  toCellModel,
  uniqueQueryColumnNames,
  type CellModel,
  type QueryTable,
  type QueryValue,
  type WorkbookModel,
} from '@cellforge/model';

/** Delimiters the reader recognizes, in the order it prefers them. */
const CANDIDATE_DELIMITERS = [',', ';', '\t', '|'] as const;

/** How many lines the delimiter detection looks at. */
const DETECTION_LINES = 5;

/** Limit Excel puts on a worksheet name. */
const MAX_SHEET_NAME_LENGTH = 31;

/** Characters Excel refuses in a worksheet name. */
const INVALID_SHEET_NAME_CHARACTERS = /[\\/?*[\]:]/g;

/** A number every reader agrees on: no thousands separator, no locale. */
const PLAIN_NUMBER = /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/;

/** A number written with a decimal comma, as a `;`-dialect file holds them. */
const COMMA_NUMBER = /^[+-]?(\d+,\d*|,\d+)([eE][+-]?\d+)?$/;

/** Text Excel would read as a boolean. */
const TRUE_WORDS = new Set(['true', 'vrai']);
const FALSE_WORDS = new Set(['false', 'faux']);

/** The dialect of a CSV file. */
export interface CsvDialect {
  /** Field delimiter; detected from the text when omitted. */
  delimiter?: string;
  /** Record separator of the output; `\r\n` by default, which Excel expects. */
  recordSeparator?: string;
  /** Neutralize fields beginning with a formula trigger (`=`, `+`, `-`, `@`, `\t`, `\r`) with a leading `'`. */
  sanitizeFormulas?: boolean;
}

/** Options of {@link csvToWorkbook}. */
export interface ReadCsvOptions extends CsvDialect {
  /** Name of the worksheet to create; the file name is the useful default. */
  sheetName?: string;
  /** Identity of the document being created. */
  id?: string;
}

/** Result of {@link workbookToCsv}. */
export interface CsvExport {
  /** The file content. */
  text: string;
  /** References of formula cells with no cached result, exported as empty. */
  unresolved: string[];
}

/** Leading characters that spreadsheet applications treat as formula triggers (CWE-1236). */
const FORMULA_TRIGGER = /^[=+\-@\t\r]/;

/**
 * Removes a byte-order mark, which a UTF-8 file written by Excel always carries.
 *
 * @param text Text to clean.
 * @returns The text without its mark.
 */
function stripByteOrderMark(text: string): string {
  return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
}

/**
 * Reads the `sep=` directive Excel writes when it exports a list.
 *
 * Case-insensitive (`sep=` or `SEP=`), supports `\r\n`, `\n` and bare `\r`,
 * and refuses `"` as a delimiter (which would collide with CSV quoting).
 *
 * @param text File content, without its byte-order mark.
 * @returns The declared delimiter and body offset, or `undefined` when absent/invalid.
 */
function separatorDirective(text: string): { delimiter: string; bodyStart: number } | undefined {
  const match = /^sep=([^\r\n"])(?:\r\n|\r|\n|$)/i.exec(text);
  if (match === null) return undefined;
  return { delimiter: match[1]!, bodyStart: match[0].length };
}

/**
 * Splits one record into fields, honouring quotes.
 *
 * @param record Record to split, without its line break.
 * @param delimiter Field delimiter.
 * @returns The fields, unquoted.
 */
function splitRecord(record: string, delimiter: string): string[] {
  const fields: string[] = [];
  let field = '';
  let quoted = false;

  for (let index = 0; index < record.length; index += 1) {
    const character = record[index]!;
    if (quoted) {
      if (character !== '"') {
        field += character;
        continue;
      }
      if (record[index + 1] === '"') {
        field += '"';
        index += 1;
        continue;
      }
      quoted = false;
      continue;
    }
    if (character === '"' && field === '') {
      quoted = true;
      continue;
    }
    if (character === delimiter) {
      fields.push(field);
      field = '';
      continue;
    }
    field += character;
  }

  fields.push(field);
  return fields;
}

/**
 * Splits text into records, keeping line breaks that sit inside quoted fields.
 *
 * Quotes only open at the start of a field (start of record or immediately after
 * `delimiter`), so a stray quote inside an unquoted field (e.g. `24" Monitor`)
 * never swallows subsequent records.
 *
 * @param text Text to split.
 * @param delimiter Field delimiter used to recognize field boundaries.
 * @param maxRecords Optional upper bound on records collected (used for delimiter detection).
 * @returns One entry per record, without its line break.
 */
function splitRecords(text: string, delimiter: string, maxRecords?: number): string[] {
  const records: string[] = [];
  let record = '';
  let quoted = false;
  let atFieldStart = true;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index]!;
    if (quoted) {
      if (character === '"') {
        if (text[index + 1] === '"') {
          record += '""';
          index += 1;
          continue;
        }
        quoted = false;
      }
      record += character;
      continue;
    }
    if (character === '"' && atFieldStart) {
      quoted = true;
      atFieldStart = false;
      record += character;
      continue;
    }
    if (character === '\n' || character === '\r') {
      if (character === '\r' && text[index + 1] === '\n') index += 1;
      records.push(record);
      if (maxRecords !== undefined && records.length >= maxRecords) return records;
      record = '';
      atFieldStart = true;
      continue;
    }
    if (character === delimiter) {
      atFieldStart = true;
      record += character;
      continue;
    }
    atFieldStart = false;
    record += character;
  }

  if (record !== '' || records.length === 0) records.push(record);
  return records;
}

/**
 * Guesses the delimiter of a file by sampling its first non-blank records.
 *
 * The winner is the candidate that splits every sampled record consistently
 * into at least two fields: a comma inside prose does not beat a semicolon
 * that delimits every line.
 *
 * @param text Text to inspect.
 * @returns The delimiter to use.
 */
export function detectDelimiter(text: string): string {
  const plain = stripByteOrderMark(text);
  const directive = separatorDirective(plain);
  if (directive !== undefined) return directive.delimiter;

  let best: { delimiter: string; score: number } = { delimiter: ',', score: 0 };

  for (const candidate of CANDIDATE_DELIMITERS) {
    const sampled = splitRecords(plain, candidate, DETECTION_LINES * 2)
      .filter((record) => record.trim() !== '')
      .slice(0, DETECTION_LINES);
    if (sampled.length === 0) continue;
    const counts = sampled.map((record) => splitRecord(record, candidate).length);
    const frequency = new Map<number, number>();
    for (const count of counts) {
      if (count < 2) continue;
      frequency.set(count, (frequency.get(count) ?? 0) + 1);
    }
    let modeCount = 0;
    let modeFreq = 0;
    for (const [count, freq] of frequency) {
      if (freq > modeFreq || (freq === modeFreq && count > modeCount)) {
        modeFreq = freq;
        modeCount = count;
      }
    }
    if (modeFreq === 0) continue;
    const allConsistent = modeFreq === counts.length ? 1 : 0;
    const score = allConsistent * 100_000 + modeFreq * 1000 + Math.min(modeCount, 999);
    if (score > best.score) best = { delimiter: candidate, score };
  }

  return best.delimiter;
}

/**
 * Parses CSV text into rows of fields.
 *
 * @param text File content.
 * @param options Delimiter override.
 * @returns One array of fields per record.
 */
export function parseCsv(text: string, options: CsvDialect = {}): string[][] {
  const plain = stripByteOrderMark(text);
  const directive = separatorDirective(plain);
  const body = directive === undefined ? plain : plain.slice(directive.bodyStart);
  const delimiter = options.delimiter ?? directive?.delimiter ?? detectDelimiter(body);
  if (body === '') return [];
  // `splitRecords` never adds a record for the terminator of the last line, so a
  // blank line in the middle stays a record — which is what Excel reads.
  return splitRecords(body, delimiter).map((record) => splitRecord(record, delimiter));
}

/**
 * Builds a cell from one CSV field.
 *
 * Surrounding blanks are only ignored when what remains is a finite number or a
 * boolean; a text field keeps them, as Excel does.
 *
 * @param field Field text.
 * @param delimiter Delimiter of the file, which tells a decimal comma from a
 *   field separator.
 * @returns The cell, or `undefined` when the field is empty.
 */
function cellFromField(field: string, delimiter: string): CellModel | undefined {
  if (field === '') return undefined;
  const text = field.trim();
  if (text === '') return toCellModel(field);

  const lower = text.toLowerCase();
  if (TRUE_WORDS.has(lower)) return toCellModel(true);
  if (FALSE_WORDS.has(lower)) return toCellModel(false);
  if ((EXCEL_ERROR_VALUES as readonly string[]).includes(text)) return toCellModel(text);
  if (PLAIN_NUMBER.test(text)) {
    const parsed = Number(text);
    if (Number.isFinite(parsed)) return toCellModel(parsed);
  }
  if (delimiter !== ',' && COMMA_NUMBER.test(text)) {
    const parsed = Number(text.replace(',', '.'));
    if (Number.isFinite(parsed)) return toCellModel(parsed);
  }
  return toCellModel(field);
}

/**
 * Turns a file name into a worksheet name Excel accepts.
 *
 * @param requested Candidate name.
 * @returns A valid name, or `Sheet1` when nothing usable remains.
 */
export function sheetNameFrom(requested: string): string {
  if (requested.trim() !== '' && isValidSheetName(requested)) return requested;
  const cleaned = requested
    .replace(INVALID_SHEET_NAME_CHARACTERS, ' ')
    .trim()
    .replace(/^'+|'+$/g, '')
    .trim()
    .slice(0, MAX_SHEET_NAME_LENGTH)
    .trim()
    .replace(/^'+|'+$/g, '')
    .trim();
  return isValidSheetName(cleaned) ? cleaned : 'Sheet1';
}

/**
 * Builds a workbook from CSV text.
 *
 * @param text File content.
 * @param options Worksheet name, document identity, and delimiter override.
 * @returns A workbook holding one worksheet.
 */
export function csvToWorkbook(text: string, options: ReadCsvOptions = {}): WorkbookModel {
  const plain = stripByteOrderMark(text);
  const directive = separatorDirective(plain);
  const body = directive === undefined ? plain : plain.slice(directive.bodyStart);
  const delimiter = options.delimiter ?? directive?.delimiter ?? detectDelimiter(body);
  const rows = body === '' ? [] : splitRecords(body, delimiter).map((record) => splitRecord(record, delimiter));

  const workbook = createEmptyWorkbook({
    firstSheetName: sheetNameFrom(options.sheetName?.trim() ?? ''),
    ...(options.id === undefined ? {} : { id: options.id }),
  });
  const sheet = workbook.sheets[0]!;

  rows.forEach((row, rowIndex) => {
    row.forEach((field, columnIndex) => {
      const cell = cellFromField(field, delimiter);
      if (cell !== undefined) sheet.cells.set(`${columnIndexToName(columnIndex)}${rowIndex + 1}`, cell);
    });
  });

  return workbook;
}

/**
 * Reads CSV text as a table of typed values, the input of a query.
 *
 * Values are typed with the same conservative rules as {@link csvToWorkbook}.
 * Records with no field at all (blank lines) are dropped, records shorter than
 * the widest are padded with empty cells, and a column the header leaves unnamed
 * is called `Column<n>`.
 *
 * @param text File content.
 * @param options Delimiter override, and whether the first record names the columns (default).
 * @returns The table; no columns when the text holds no record.
 */
export function csvToTable(text: string, options: CsvDialect & { headers?: boolean } = {}): QueryTable {
  const plain = stripByteOrderMark(text);
  const directive = separatorDirective(plain);
  const body = directive === undefined ? plain : plain.slice(directive.bodyStart);
  const delimiter = options.delimiter ?? directive?.delimiter ?? detectDelimiter(body);
  const records =
    body === ''
      ? []
      : splitRecords(body, delimiter)
          .map((record) => splitRecord(record, delimiter))
          .filter((record) => record.some((field) => field !== ''));
  if (records.length === 0) return { columns: [], rows: [] };

  const width = records.reduce((max, record) => Math.max(max, record.length), 0);
  const headed = options.headers !== false;
  const names = headed ? records[0]! : [];
  const columns = uniqueQueryColumnNames(Array.from({ length: width }, (_, index) => names[index] ?? ''));
  const rows = (headed ? records.slice(1) : records).map((record) =>
    columns.map((_, index): QueryValue => {
      const field = record[index];
      if (field === undefined) return null;
      return cellFromField(field, delimiter)?.v ?? null;
    }),
  );
  return { columns, rows };
}

/**
 * Neutralizes spreadsheet formula triggers when CSV formula sanitization is enabled.
 *
 * @param value Field text.
 * @returns Text prefixed with `'` if it begins with `=`, `+`, `-`, `@`, `\t` or `\r`.
 */
function sanitizeFormulaField(value: string): string {
  return FORMULA_TRIGGER.test(value) ? `'${value}` : value;
}

/**
 * Renders one field, quoting it when a reader could not split it back.
 *
 * @param value Field text.
 * @param delimiter Field delimiter.
 * @returns The field as it appears in the file.
 */
function quoteField(value: string, delimiter: string): string {
  const needsQuotes =
    value.includes(delimiter) ||
    value.includes('"') ||
    value.includes('\n') ||
    value.includes('\r') ||
    value !== value.trim();
  return needsQuotes ? `"${value.replace(/"/g, '""')}"` : value;
}

/**
 * Renders one cell the way Excel exports it: values, never formulas.
 *
 * @param cell Cell to render.
 * @param reference A1 reference of the cell.
 * @param unresolved Receives the reference of a formula with no cached result.
 * @returns The field text.
 */
function fieldOf(cell: CellModel | undefined, reference: string, unresolved: string[]): string {
  if (cell === undefined) return '';
  if (cell.t === 'd' && cell.w !== undefined && cell.w !== '') return cell.w;
  if (cell.v !== undefined) {
    if (typeof cell.v === 'number') return String(cell.v);
    if (typeof cell.v === 'boolean') return cell.v ? 'TRUE' : 'FALSE';
    return String(cell.v);
  }
  if (cell.f !== undefined) {
    // A formula this application never evaluated has no value to export.
    unresolved.push(reference);
    return '';
  }
  return cellDisplayText(cell);
}

/**
 * Serializes one worksheet to CSV.
 *
 * @param model Workbook to export.
 * @param options Worksheet index and dialect of the output.
 * @returns The file content, and the formula cells that could not be resolved.
 * @throws RangeError when an explicit `sheetIndex` is out of bounds.
 */
export function workbookToCsv(
  model: WorkbookModel,
  options: CsvDialect & { sheetIndex?: number } = {},
): CsvExport {
  let sheet = model.sheets[model.activeSheet] ?? model.sheets[0];
  if (options.sheetIndex !== undefined) {
    if (!Number.isInteger(options.sheetIndex) || options.sheetIndex < 0 || options.sheetIndex >= model.sheets.length) {
      throw new RangeError(`Sheet index ${options.sheetIndex} is out of bounds.`);
    }
    sheet = model.sheets[options.sheetIndex];
  }
  const used = sheet === undefined ? undefined : getUsedRange(sheet);
  if (sheet === undefined || used === undefined) return { text: '', unresolved: [] };

  const delimiter = options.delimiter ?? ',';
  const separator = options.recordSeparator ?? '\r\n';
  const sanitize = options.sanitizeFormulas === true;
  const unresolved: string[] = [];
  const lines: string[] = [];

  for (let row = used.start.row; row <= used.end.row; row += 1) {
    const fields: string[] = [];
    for (let column = used.start.col; column <= used.end.col; column += 1) {
      const reference = `${columnIndexToName(column)}${row + 1}`;
      const cell = sheet.cells.get(reference);
      let field = fieldOf(cell, reference, unresolved);
      if (sanitize && cell?.t !== 'n') field = sanitizeFormulaField(field);
      fields.push(quoteField(field, delimiter));
    }
    lines.push(fields.join(delimiter));
  }

  return { text: lines.join(separator) + separator, unresolved };
}

/**
 * Serializes rows of text to CSV.
 *
 * @param rows Row-major fields.
 * @param options Dialect of the output.
 * @returns The file content.
 */
export function serializeCsv(rows: readonly (readonly string[])[], options: CsvDialect = {}): string {
  const delimiter = options.delimiter ?? ',';
  const separator = options.recordSeparator ?? '\r\n';
  const sanitize = options.sanitizeFormulas === true;
  return rows
    .map((row) => row.map((field) => quoteField(sanitize ? sanitizeFormulaField(field) : field, delimiter)).join(delimiter))
    .join(separator);
}
