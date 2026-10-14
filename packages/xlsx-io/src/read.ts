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
  serialToParts,
  type CellModel,
  type CellRange,
  type CellStyleModel,
  type CellType,
  type DocumentPropsModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';
// eslint-disable-next-line no-restricted-imports -- the only entry point the library exposes
import { read } from 'xlsx-format';

import { extractCharts } from './charts.js';
import { extractPivots } from './pivots.js';
import { extractTables } from './tables.js';
import { extractExternalLinks } from './external-links.js';
import { extractQueries } from './queries.js';
import { extractComments } from './comments.js';
import { extractDrawings } from './drawings.js';
import { inventoryWorkbook, reportDegradation, type CompatibilityReport } from './report.js';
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
 * @throws Error when the content is not a readable workbook.
 */
export async function readWorkbook(
  bytes: Uint8Array,
  options: ReadWorkbookOptions = {},
): Promise<ReadWorkbookResult> {
  const report = inventoryWorkbook(bytes, { scanSheetXml: options.deepInspection ?? true });

  let workbook: XlsxWorkbook;
  try {
    workbook = (await read(readableArchive(bytes), {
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
    throw new Error(`Unreadable workbook: ${error instanceof Error ? error.message : String(error)}`);
  }

  const styles = createStyleTable();
  const dateSystem: '1900' | '1904' = workbook.Workbook?.WBProps?.date1904 === true ? '1904' : '1900';
  const sheets: SheetModel[] = [];
  /**
   * Worksheet identity, by the index the file uses to scope a defined name.
   *
   * A name scoped to a sheet is written with a sheet *index*, and the model
   * scopes it with the sheet's *id*. Mapping the index to the name instead —
   * which is what this used to do — meant the scope never matched again, and a
   * sheet-scoped name came back workbook-scoped, in silence.
   */
  const sheetIds: (string | undefined)[] = [];

  workbook.SheetNames.forEach((name, index) => {
    const source = workbook.Sheets[name];
    if (source === undefined) return;
    const usedName = name.trim() === '' ? `Sheet${index + 1}` : name;
    const sheet = sheetFromXlsx(usedName, source, styles, report, dateSystem);
    // The workbook part is where a worksheet says whether it is hidden, and the
    // library keeps that flag out of the sheet record. Not reading it meant a
    // hidden sheet came back visible and the next save made that true.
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
    activeSheet: Math.max(0, (workbook.Workbook?.Sheets ?? []).findIndex((sheet) => sheet.Hidden === undefined || sheet.Hidden === 0)),
    preservedParts: new Map(),
    preservedWorkbookElements: new Map(),
    definedNames: (workbook.Workbook?.Names ?? []).map((name) => ({
      name: name.Name,
      refersTo: name.Ref,
      ...(name.Sheet === undefined || name.Sheet < 0 || sheetIds[name.Sheet] === undefined
        ? {}
        : { sheetId: sheetIds[name.Sheet]! }),
      ...(name.Hidden === true ? { hidden: true } : {}),
    })),
    props: documentProps(workbook),
  };

  // Italic, underline, strikethrough, the border styles other than thin and
  // medium, pattern fills, most alignment attributes, and row and column
  // grouping never reach the library's own records, so they are recovered from
  // the archive itself.
  const findings = mergeRawParts(model, bytes);
  // Charts are lifted out of the carried parts so the grid can show and edit
  // them; unsupported kinds keep their DrawingML verbatim on the model.
  extractCharts(model);
  // Pivot tables and their caches are lifted the same way: editable ones are
  // regenerated on save; imported ones keep their parts on the model.
  extractPivots(model);
  // Tables are lifted only when this application wrote them (stamped, and
  // byte-identical once re-serialized); every other table stays carried.
  extractTables(model);
  // Links to other workbooks: lifted only when every one is a plain workbook link.
  extractExternalLinks(model);
  // Saved imports (CSV, JSON, web): lifted only from the part this application wrote.
  extractQueries(model);
  // Notes follow the same rule: lifted only when written by this application.
  extractComments(model);
  // Pictures and shapes likewise — after the charts, whose extraction leaves them the drawing.
  extractDrawings(model);
  if (findings.fontAttributes) {
    reportDegradation(report, 'fontAttributes');
  }
  if (findings.defaultFormats) {
    // Not carried, and said rather than dropped: a row or a column can state the
    // format its own cells use, and the statement is an index into a table this
    // application rebuilds on every save. Writing that index back would point at
    // another format; what a save does instead is leave the cells unstyled.
    reportDegradation(report, 'defaultFormats');
  }
  if (findings.themeColors) {
    reportDegradation(report, 'themeColors');
  }
  if (findings.gradientFill) {
    reportDegradation(report, 'gradientFills');
  }
  if (findings.richText) {
    // The value is kept and the formatting inside the cell is not, which no model
    // comparison can see: the report is the only place it can be said.
    reportDegradation(report, 'richText');
  }

  return { model, report };
}

/**
 * Builds a worksheet from its file representation.
 *
 * @param name Worksheet name.
 * @param source Worksheet record.
 * @param styles Style table being filled.
 * @param report Report receiving degradations found while mapping.
 * @param dateSystem Date system of the workbook.
 * @returns The worksheet.
 */
function sheetFromXlsx(
  name: string,
  source: XlsxWorksheet,
  styles: ReturnType<typeof createStyleTable>,
  report: CompatibilityReport,
  dateSystem: '1900' | '1904',
): SheetModel {
  const sheet: SheetModel = {
    id: `sheet-${name}`,
    name: name.length > 31 ? name.slice(0, 31) : name,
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
    if (filterRange !== undefined && !(filterRange.start.row === 0 && filterRange.start.col === 0 && filterRange.end.col === 0)) {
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

  const formula =
    source.f === undefined || source.f === ''
      ? undefined
      : fromFileFormula(normalizeSpreadsheetNewlines(source.f));
  if (type === undefined) {
    // Excel omits `t` on a cell whose result is a number and on one that holds
    // nothing but a format, so the formula and the style decide between them.
    if (formula !== undefined) type = 'n';
    else if (styleIndex !== undefined) type = 'z';
    else return undefined;
  }
  if (type === 'z' && styleIndex === undefined) return undefined;

  const cell: CellModel = { t: type };
  if (typeof value === 'string') cell.v = normalizeSpreadsheetNewlines(value);
  else if (value !== undefined) cell.v = value as number | boolean;
  if (formula !== undefined) cell.f = formula;
  if (source.F !== undefined && source.F !== '') cell.F = source.F;
  if (source.D === true) cell.D = true;
  // `General` is the absence of a format, not a format of its own.
  if (source.z !== undefined && source.z !== '' && source.z !== 'General') cell.z = String(source.z);
  if (source.l?.Target !== undefined) {
    cell.l = { target: source.l.Target, ...(source.l.Tooltip === undefined ? {} : { tooltip: source.l.Tooltip }) };
  }
  if (styleIndex !== undefined) cell.s = styleIndex;
  return cell;
}

/**
 * Maps the type a file declares onto the model's own.
 *
 * The library reports `str` for the text result of a formula, which is a string
 * cell in every way that matters here; anything unrecognized is treated as
 * undeclared rather than trusted.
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
 * Converts a `Date` from a file into the serial of the workbook's date system.
 *
 * @param date Date read from the file.
 * @param dateSystem Date system of the workbook.
 * @returns The serial number for that calendar day.
 */
function serialFromDate(date: Date, dateSystem: '1900' | '1904'): number {
  const index = Date.UTC(date.getUTCFullYear(), date.getUTCMonth(), date.getUTCDate());
  const epoch = Date.UTC(1899, 11, 30);
  const days = Math.round((index - epoch) / 86_400_000);
  return dateSystem === '1904' ? days - 1462 : days;
}

/**
 * Converts a file style record into the model style.
 *
 * Only what the library kept is read here; the parts it refuses are recovered
 * from the raw XML by `mergeStyleExtras`, so a fill read here is a flat one and
 * a border edge is thin or medium.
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
  if (source.Creator !== undefined) props.creator = source.Creator;
  if (source.LastModifiedBy !== undefined) props.lastModifiedBy = source.LastModifiedBy;
  if (source.Keywords !== undefined) props.keywords = source.Keywords;
  if (source.Description !== undefined) props.description = source.Description;
  if (source.CreatedDate !== undefined) props.created = String(source.CreatedDate);
  if (source.ModifiedDate !== undefined) props.modified = String(source.ModifiedDate);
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

/** Re-exported so callers can format a range without importing the model. */
export type { CellRange };

/** Exposed for the differential harness, which compares serials against Excel. */
export { serialToParts };
