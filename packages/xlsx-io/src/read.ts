/**
 * Reading `.xlsx` into the document model.
 *
 * Values are taken as the file stores them: numbers stay numbers, dates stay
 * serial numbers, error values keep their type. That is what makes a subsequent
 * save faithful, and it is why no JavaScript `Date` is created on this path.
 */

import {
  createStyleTable,
  internStyle,
  normalizeRange,
  parseRange,
  partsToSerial,
  type CellModel,
  type CellStyleModel,
  type CellType,
  type DocumentPropsModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';
// eslint-disable-next-line no-restricted-imports -- the only entry point the library exposes
import { read } from 'xlsx-format';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import { decryptWorkbookBytes, isEncryptedWorkbook } from './encryption.js';
import { extractCharts } from './charts.js';
import { extractPivots } from './pivots.js';
import { extractTables } from './tables.js';
import { extractExternalLinks } from './external-links.js';
import { extractQueries } from './queries.js';
import { extractComments } from './comments.js';
import { extractDrawings } from './drawings.js';
import { extractSheetRules } from './rules.js';
import { extractSparklines } from './sparklines.js';
import { extractRichText } from './rich-text.js';
import { extractScripts } from './scripts.js';
import { extractSheetProtection } from './protection.js';
import { extractThreadedComments } from './threaded-comments.js';
import { extractSlicers } from './slicers.js';
import {
  inventoryArchive,
  inventoryWorkbook,
  reportDegradation,
  type CompatibilityReport,
} from './report.js';
import { errorTextOf } from './errors.js';
import { fromFileFormula } from './formula-names.js';
import { mergeRawParts, readableArchive } from './ooxml.js';
import { normalizeSpreadsheetNewlines } from './xml-text.js';
import {
  isWorksheetMetadataKey,
  type XlsxCell,
  type XlsxCellStyle,
  type XlsxWorkbook,
  type XlsxWorksheet,
} from './xlsx-types.js';

/** Options of {@link readWorkbook}. */
export interface ReadWorkbookOptions {
  /** Keep the document id, so a reload replaces the same document identity. */
  id?: string;
  /**
   * Look inside worksheet XML for conditional formatting, data validation, and
   * sheet protection. On by default: the report is only useful if it is complete.
   */
  deepInspection?: boolean;
  /** Optional password used to decrypt password-protected ECMA-376 `.xlsx` workbooks. */
  password?: string;
}

/** Result of reading a workbook. */
export interface ReadWorkbookResult {
  model: WorkbookModel;
  report: CompatibilityReport;
}

/**
 * Reads an `.xlsx` file into the model.
 *
 * @param bytes Content of the file.
 * @param options Document identity and inspection depth.
 * @returns The model and its compatibility report.
 * @throws {ArchiveLimitError} When archive ceilings or path-safety checks fail.
 * @throws {Error} When the content is not a readable workbook.
 */
export async function readWorkbook(
  rawBytes: Uint8Array,
  options: ReadWorkbookOptions = {},
): Promise<ReadWorkbookResult> {
  const bytes = isEncryptedWorkbook(rawBytes)
    ? await decryptWorkbookBytes(rawBytes, options.password)
    : rawBytes;
  // Decompress once and share across inventory, pre-read repair, and raw XML merge.
  let unzipped: Record<string, Uint8Array> | undefined;
  try {
    unzipped = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    // Non-ZIP input: let `inventoryWorkbook` produce an empty report and `read` fail cleanly.
  }

  const report =
    unzipped !== undefined
      ? inventoryArchive(unzipped, { scanSheetXml: options.deepInspection ?? true })
      : inventoryWorkbook(bytes, { scanSheetXml: options.deepInspection ?? true });

  let workbook: XlsxWorkbook;
  try {
    workbook = (await read(readableArchive(bytes, unzipped), {
      type: 'array',
      cellStyles: true,
      cellNF: true,
      cellText: true,
      cellFormula: true,
      // Excel keeps a formatted empty cell in the file, so the model has to keep
      // it too; without this the library discards every `<c r="A1" s="3"/>`.
      sheetStubs: true,
    })) as unknown as XlsxWorkbook;
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    throw new Error(`Unreadable workbook: ${error instanceof Error ? error.message : String(error)}`);
  }

  const styles = createStyleTable();
  const dateSystem: '1900' | '1904' = workbook.Workbook?.WBProps?.date1904 === true ? '1904' : '1900';
  const sheets: SheetModel[] = [];
  const usedSheetIds = new Set<string>();
  const usedSheetNames = new Set<string>();
  const sheetIds: (string | undefined)[] = [];

  workbook.SheetNames.forEach((name, index) => {
    const source = workbook.Sheets[name];
    if (source === undefined) return;
    const baseName = (name.trim() === '' ? `Sheet${index + 1}` : name).slice(0, 31);
    const uniqueName = deduplicateSheetName(baseName, usedSheetNames);
    const uniqueId = deduplicateSheetId(`sheet-${uniqueName}`, usedSheetIds);
    const sheet = sheetFromXlsx(uniqueId, uniqueName, source, styles, dateSystem);
    const hidden = (workbook.Workbook?.Sheets ?? [])[index]?.Hidden;
    sheet.visibility = hidden === 1 ? 'hidden' : hidden === 2 ? 'veryHidden' : 'visible';
    sheets.push(sheet);
    sheetIds[index] = sheet.id;
  });

  const model: WorkbookModel = {
    id: options.id ?? `workbook-${Math.random().toString(36).slice(2, 10)}`,
    sheets: sheets.length > 0 ? sheets : [emptySheet()],
    styles,
    dateSystem,
    activeSheet: Math.max(
      0,
      (workbook.Workbook?.Sheets ?? []).findIndex((sheet) => sheet.Hidden === undefined || sheet.Hidden === 0),
    ),
    preservedParts: new Map(),
    preservedWorkbookElements: new Map(),
    definedNames: (workbook.Workbook?.Names ?? []).map((name) => ({
      name: name.Name,
      refersTo: fromFileFormula(normalizeSpreadsheetNewlines(name.Ref)),
      ...(name.Sheet === undefined || name.Sheet < 0 || sheetIds[name.Sheet] === undefined
        ? {}
        : { sheetId: sheetIds[name.Sheet]! }),
      ...(name.Hidden === true ? { hidden: true } : {}),
    })),
    props: documentProps(workbook),
  };

  const findings = mergeRawParts(model, bytes, unzipped);
  extractCharts(model);
  extractPivots(model);
  extractTables(model);
  extractExternalLinks(model);
  extractQueries(model);
  extractComments(model);
  extractDrawings(model);
  extractSheetRules(model);
  extractSparklines(model);
  extractScripts(model);
  extractSheetProtection(model);
  extractThreadedComments(model);
  extractSlicers(model);
  const richTextResult = extractRichText(unzipped, model);
  if (unzipped !== undefined) {
    findings.richText = richTextResult.hasUnmodeledRichText;
  }
  if (findings.fontAttributes) {
    reportDegradation(report, 'fontAttributes');
  }
  if (findings.defaultFormats) {
    reportDegradation(report, 'defaultFormats');
  }
  if (findings.themeColors) {
    reportDegradation(report, 'themeColors');
  }
  if (findings.gradientFill) {
    reportDegradation(report, 'gradientFills');
  }
  if (findings.richText) {
    reportDegradation(report, 'richText');
  }
  if (findings.cellProtection) {
    // Cell-level `<protection locked="0"/hidden="1"/>` is not preserved yet;
    // never report `sheetProtection` as fully preserved when cell protection is lost.
    report.preserved = report.preserved.filter((entry) => entry.feature !== 'sheetProtection');
    reportDegradation(report, 'sheetProtection');
  }
  if (findings.richMetadata) {
    reportDegradation(report, 'preservedParts');
  }

  return { model, report };
}

/** Ensures a 31-char worksheet name does not collide with an earlier sheet. */
function deduplicateSheetName(candidate: string, used: Set<string>): string {
  const key = candidate.toLowerCase();
  if (!used.has(key)) {
    used.add(key);
    return candidate;
  }
  let suffix = 2;
  while (true) {
    const tag = ` (${String(suffix)})`;
    const next = `${candidate.slice(0, Math.max(1, 31 - tag.length))}${tag}`;
    if (!used.has(next.toLowerCase())) {
      used.add(next.toLowerCase());
      return next;
    }
    suffix += 1;
  }
}

/** Ensures a worksheet id is unique within the workbook. */
function deduplicateSheetId(candidate: string, used: Set<string>): string {
  if (!used.has(candidate)) {
    used.add(candidate);
    return candidate;
  }
  let suffix = 2;
  while (used.has(`${candidate}-${String(suffix)}`)) suffix += 1;
  const next = `${candidate}-${String(suffix)}`;
  used.add(next);
  return next;
}

/**
 * Builds a worksheet from its file representation.
 *
 * @param id Unique worksheet id.
 * @param name Worksheet name (<= 31 chars, unique).
 * @param source Worksheet record.
 * @param styles Style table being filled.
 * @param dateSystem Date system of the workbook.
 * @returns The worksheet.
 */
function sheetFromXlsx(
  id: string,
  name: string,
  source: XlsxWorksheet,
  styles: ReturnType<typeof createStyleTable>,
  dateSystem: '1900' | '1904',
): SheetModel {
  const sheet: SheetModel = {
    id,
    name,
    visibility: 'visible',
    cells: new Map(),
    merges: [],
    panes: { frozenRows: 0, frozenCols: 0 },
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenCols: new Set(),
    hiddenRows: new Set(),
    rowLevels: new Map(),
    colLevels: new Map(),
    preservedElements: new Map(),
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
  };

  for (const [key, rawCell] of Object.entries(source)) {
    if (isWorksheetMetadataKey(key)) continue;
    const cell = cellFromXlsx(rawCell as XlsxCell, styles, dateSystem);
    if (cell !== undefined) sheet.cells.set(key.toUpperCase(), cell);
  }

  for (const merge of source['!merges'] ?? []) {
    sheet.merges.push(
      normalizeRange({
        start: { row: merge.s.r, col: merge.s.c },
        end: { row: merge.e.r, col: merge.e.c },
      }),
    );
  }

  (source['!cols'] ?? []).forEach((column, index) => {
    if (column?.width !== undefined) sheet.colWidths.set(index, column.width);
    else if (column?.wch !== undefined) sheet.colWidths.set(index, column.wch);
    if (column?.hidden === true) sheet.hiddenCols.add(index);
  });

  (source['!rows'] ?? []).forEach((row, index) => {
    if (row?.hpt !== undefined) sheet.rowHeights.set(index, row.hpt);
    if (row?.hidden === true) sheet.hiddenRows.add(index);
  });

  const view = source['!views']?.[0];
  if (view !== undefined) {
    sheet.panes = { frozenRows: view.ySplit ?? 0, frozenCols: view.xSplit ?? 0 };
  }

  const filterReference = source['!autofilter']?.ref;
  if (typeof filterReference === 'string') {
    const filterRange = parseRange(filterReference);
    // Only ignore the degenerate single-cell `A1:A1` placeholder; keep single-column ranges like `A1:A100`.
    if (
      filterRange !== undefined &&
      !(
        filterRange.start.row === 0 &&
        filterRange.start.col === 0 &&
        filterRange.end.row === 0 &&
        filterRange.end.col === 0
      )
    ) {
      sheet.autoFilter = filterRange;
    }
  }

  return sheet;
}

/**
 * Builds a cell from its file representation.
 *
 * @param source Cell record.
 * @param styles Style table being filled.
 * @param dateSystem Date system of the workbook.
 * @returns The cell, or `undefined` when the record carries nothing.
 */
function cellFromXlsx(
  source: XlsxCell | undefined,
  styles: ReturnType<typeof createStyleTable>,
  dateSystem: '1900' | '1904',
): CellModel | undefined {
  if (source === undefined || source === null) return undefined;

  const style = styleFromXlsx(source.s);
  const styleIndex = style === undefined ? undefined : internStyle(styles, style);

  // `cellDates: false` keeps dates as serials; a Date object here means the file
  // stated one explicitly, and it is normalized back to a serial.
  let value = source.v;
  let type = cellTypeOf(source.t);
  if (value instanceof Date) {
    type = 'd';
    value = serialFromDate(value, dateSystem);
  }

  // Files store errors as small integers; the model stores the text Excel shows.
  if (type === 'e' && typeof value === 'number') {
    value = errorTextOf(value) ?? String(value);
  }
  // Empty `<v></v>` tags inside formula or numeric cells parse as `NaN` in
  // `xlsx-format`. Treat non-finite numbers as absent so uncached formulas stay
  // uncached instead of serializing `<v>NaN</v>`.
  if (typeof value === 'number' && !Number.isFinite(value)) {
    value = undefined;
  }

  const formula =
    source.f === undefined || source.f === ''
      ? undefined
      : fromFileFormula(normalizeSpreadsheetNewlines(source.f));
  const hasHyperlink = source.l?.Target !== undefined;
  const hasNumFmt = source.z !== undefined && source.z !== '' && source.z !== 'General';
  if (type === undefined) {
    // Excel omits `t` on a cell whose result is a number and on one that holds
    // nothing but a format or hyperlink.
    if (formula !== undefined) type = 'n';
    else if (styleIndex !== undefined || hasHyperlink || hasNumFmt) type = 'z';
    else return undefined;
  }
  if (type === 'z' && styleIndex === undefined && !hasHyperlink && !hasNumFmt) return undefined;

  const cell: CellModel = { t: type };
  if (typeof value === 'string') cell.v = normalizeSpreadsheetNewlines(value);
  else if (value !== undefined) cell.v = value as number | boolean;
  if (formula !== undefined) cell.f = formula;
  if (source.F !== undefined && source.F !== '') cell.F = source.F;
  if (source.D === true) cell.D = true;
  // `General` is the absence of a format, not a format of its own.
  if (hasNumFmt) cell.z = String(source.z);
  if (source.l?.Target !== undefined) {
    cell.l = { target: source.l.Target, ...(source.l.Tooltip === undefined ? {} : { tooltip: source.l.Tooltip }) };
  }
  if (styleIndex !== undefined) cell.s = styleIndex;
  return cell;
}

/**
 * Maps the type a file declares onto the model's own.
 *
 * @param declared Type read from the file.
 * @returns The model cell type, or `undefined` when the file declared none.
 */
function cellTypeOf(declared: string | undefined): CellType | undefined {
  switch (declared) {
    case 'n':
    case 's':
    case 'b':
    case 'e':
    case 'd':
    case 'z':
      return declared;
    case 'str':
      return 's';
    default:
      return undefined;
  }
}

/**
 * Converts a `Date` from a file into the serial of the workbook's date system,
 * delegating calendar math to `partsToSerial` and preserving fractional time.
 *
 * @param date Date read from the file.
 * @param dateSystem Date system of the workbook.
 * @returns The serial number for that date/time.
 */
function serialFromDate(date: Date, dateSystem: '1900' | '1904'): number {
  const daySerial = partsToSerial(
    {
      year: date.getUTCFullYear(),
      month: date.getUTCMonth() + 1,
      day: date.getUTCDate(),
    },
    dateSystem,
  );
  const timeFraction =
    (date.getUTCHours() * 3600 +
      date.getUTCMinutes() * 60 +
      date.getUTCSeconds() +
      date.getUTCMilliseconds() / 1000) /
    86_400;
  return timeFraction === 0 ? daySerial : daySerial + timeFraction;
}

/**
 * Converts a file style record into the model style.
 *
 * @param source Style record.
 * @returns The model style, or `undefined` when nothing is set.
 */
function styleFromXlsx(source: XlsxCellStyle | undefined): CellStyleModel | undefined {
  if (source === undefined || source === null) return undefined;
  const style: CellStyleModel = {};

  if (source.font !== undefined) {
    const font: NonNullable<CellStyleModel['font']> = {};
    if (source.font.name !== undefined) font.name = source.font.name;
    if (source.font.size !== undefined) font.size = source.font.size;
    if (source.font.bold !== undefined) font.bold = source.font.bold;
    const color = source.font.color?.argb ?? source.font.color?.rgb;
    if (color !== undefined) font.color = color.toUpperCase();
    if (Object.keys(font).length > 0) style.font = font;
  }

  if (source.fill !== undefined) {
    const color = source.fill.fgColor?.argb ?? source.fill.fgColor?.rgb ?? source.fill.bgColor?.argb ?? source.fill.bgColor?.rgb;
    if (color !== undefined) style.fill = { pattern: source.fill.patternType ?? 'solid', fgColor: color.toUpperCase() };
  }

  if (source.border !== undefined) {
    const border: NonNullable<CellStyleModel['border']> = {};
    const sides = [
      ['top', source.border.top],
      ['right', source.border.right],
      ['bottom', source.border.bottom],
      ['left', source.border.left],
    ] as const;
    for (const [side, edge] of sides) {
      if (edge?.style === undefined) continue;
      const color = edge.color?.argb ?? edge.color?.rgb;
      border[side] = { style: edge.style, ...(color === undefined ? {} : { color: color.toUpperCase() }) };
    }
    if (Object.keys(border).length > 0) style.border = border;
  }

  if (source.alignment !== undefined) {
    const alignment: NonNullable<CellStyleModel['alignment']> = {};
    if (source.alignment.horizontal !== undefined) alignment.horizontal = source.alignment.horizontal;
    if (source.alignment.vertical !== undefined) alignment.vertical = source.alignment.vertical;
    if (source.alignment.wrapText !== undefined) alignment.wrapText = source.alignment.wrapText;
    if (Object.keys(alignment).length > 0) style.alignment = alignment;
  }

  if (source.numFmt !== undefined && source.numFmt !== '') style.numFmt = String(source.numFmt);

  return Object.keys(style).length === 0 ? undefined : style;
}

/** Formats a property date value cleanly as ISO-8601 when given a `Date`. */
function formatPropDate(value: Date | string): string | undefined {
  if (value instanceof Date) {
    return Number.isNaN(value.getTime()) ? undefined : value.toISOString();
  }
  return value === '' ? undefined : value;
}

/**
 * Extracts document properties.
 *
 * @param workbook Workbook record.
 * @returns Properties to keep on the model.
 */
function documentProps(workbook: XlsxWorkbook): DocumentPropsModel {
  const source = workbook.Props ?? {};
  const props: DocumentPropsModel = {};
  if (source.Title !== undefined) props.title = source.Title;
  if (source.Subject !== undefined) props.subject = source.Subject;
  const creator = source.Creator ?? source.Author;
  if (creator !== undefined) props.creator = creator;
  const lastModifiedBy = source.LastModifiedBy ?? source.LastAuthor;
  if (lastModifiedBy !== undefined) props.lastModifiedBy = lastModifiedBy;
  if (source.Keywords !== undefined) props.keywords = source.Keywords;
  const description = source.Description ?? source.Comments;
  if (description !== undefined) props.description = description;
  if (source.CreatedDate !== undefined) {
    const created = formatPropDate(source.CreatedDate);
    if (created !== undefined) props.created = created;
  }
  if (source.ModifiedDate !== undefined) {
    const modified = formatPropDate(source.ModifiedDate);
    if (modified !== undefined) props.modified = modified;
  }
  return props;
}

/**
 * Produces an empty worksheet so that the model invariant always holds.
 *
 * @returns An empty worksheet.
 */
function emptySheet(): SheetModel {
  return {
    id: 'sheet-1',
    name: 'Sheet1',
    visibility: 'visible',
    cells: new Map(),
    merges: [],
    panes: { frozenRows: 0, frozenCols: 0 },
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenCols: new Set(),
    hiddenRows: new Set(),
    rowLevels: new Map(),
    colLevels: new Map(),
    preservedElements: new Map(),
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
  };
}
