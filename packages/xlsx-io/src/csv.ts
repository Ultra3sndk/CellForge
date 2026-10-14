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
 * @param text File content, without its byte-order mark.
 * @returns The declared delimiter, or `undefined` when the file declares none.
 */
function separatorDirective(text: string): string | undefined {
  return /^sep=(.)\r?\n/.exec(text)?.[1];
}

/**
 * Removes the directive line, which is not a record.
 *
 * @param text File content, without its byte-order mark.
 * @returns The content a reader should parse.
 */
function bodyOf(text: string, declared: string | undefined): string {
  if (declared === undefined) return text;
  const lineBreak = text.indexOf('\n');
  return lineBreak < 0 ? '' : text.slice(lineBreak + 1);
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
 * Splits text into records, keeping the line breaks that sit inside quotes.
 *
 * @param text Text to split.
 * @returns One entry per record, without its line break.
 */
function splitRecords(text: string): string[] {
  const records: string[] = [];
  let record = '';
  let quoted = false;

  for (let index = 0; index < text.length; index += 1) {
    const character = text[index]!;
    if (character === '"') {
      quoted = !quoted;
      record += character;
      continue;
    }
    if (!quoted && (character === '\n' || character === '\r')) {
      if (character === '\r' && text[index + 1] === '\n') index += 1;
      records.push(record);
      record = '';
      continue;
    }
    record += character;
  }

  if (record !== '' || records.length === 0) records.push(record);
  return records;
}

/**
 * Guesses the delimiter of a file.
 *
 * The winner is the candidate that splits the first lines into the same number
 * of fields greater than one: a comma inside prose does not beat a semicolon
 * that delimits every line.
 *
 * @param text Text to inspect.
 * @returns The delimiter to use.
 */
export function detectDelimiter(text: string): string {
  const plain = stripByteOrderMark(text);
  const declared = separatorDirective(plain);
  if (declared !== undefined) return declared;

  const records = splitRecords(plain).slice(0, DETECTION_LINES);
  let best: { delimiter: string; score: number } = { delimiter: ',', score: 0 };

  for (const candidate of CANDIDATE_DELIMITERS) {
    const counts = records.map((record) => splitRecord(record, candidate).length);
    const first = counts[0] ?? 1;
    if (first < 2) continue;
    const consistent = counts.filter((count) => count === first).length;
    const score = consistent * 1000 + first;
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
  const declared = separatorDirective(plain);
  const body = bodyOf(plain, declared);
  const delimiter = options.delimiter ?? declared ?? detectDelimiter(body);
  if (body === '') return [];
  // `splitRecords` never adds a record for the terminator of the last line, so a
  // blank line in the middle stays a record — which is what Excel reads.
  return splitRecords(body).map((record) => splitRecord(record, delimiter));
}

/**
 * Builds a cell from one CSV field.
 *
 * Surrounding blanks are only ignored when what remains is a number or a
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
  if (PLAIN_NUMBER.test(text)) return toCellModel(Number(text));
  if (delimiter !== ',' && COMMA_NUMBER.test(text)) return toCellModel(Number(text.replace(',', '.')));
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
    .replace(/^'+|'+$/g, '')
    .trim()
    .slice(0, MAX_SHEET_NAME_LENGTH)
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
  const declared = separatorDirective(plain);
  const delimiter = options.delimiter ?? declared ?? detectDelimiter(bodyOf(plain, declared));
  const rows = parseCsv(text, { delimiter });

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
  const declared = separatorDirective(plain);
  const delimiter = options.delimiter ?? declared ?? detectDelimiter(bodyOf(plain, declared));
  const records = parseCsv(text, { delimiter }).filter((record) => record.some((field) => field !== ''));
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
 */
export function workbookToCsv(
  model: WorkbookModel,
  options: CsvDialect & { sheetIndex?: number } = {},
): CsvExport {
  const sheet = model.sheets[options.sheetIndex ?? model.activeSheet] ?? model.sheets[0];
  const used = sheet === undefined ? undefined : getUsedRange(sheet);
  if (sheet === undefined || used === undefined) return { text: '', unresolved: [] };

  const delimiter = options.delimiter ?? ',';
  const separator = options.recordSeparator ?? '\r\n';
  const unresolved: string[] = [];
  const lines: string[] = [];

  for (let row = used.start.row; row <= used.end.row; row += 1) {
    const fields: string[] = [];
    for (let column = used.start.col; column <= used.end.col; column += 1) {
      const reference = `${columnIndexToName(column)}${row + 1}`;
      fields.push(quoteField(fieldOf(sheet.cells.get(reference), reference, unresolved), delimiter));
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
  return rows.map((row) => row.map((field) => quoteField(field, delimiter)).join(delimiter)).join(separator);
}
