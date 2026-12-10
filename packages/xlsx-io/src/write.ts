/**
 * Writing the document model to `.xlsx`.
 *
 * The output is built from the model alone, so what a file contains after a save
 * is exactly what the model holds. Anything the writer cannot express is recorded
 * as a degradation in the report rather than dropped in silence.
 */

import { zipSync } from 'fflate';
import {
  formatRangeA1,
  normalizeRange,
  resolveStyle,
  type CellModel,
  type CellRange,
  type CellStyleModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';
// eslint-disable-next-line no-restricted-imports -- the only entry point the library exposes
import { write } from 'xlsx-format';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import { encryptWorkbookBytes } from './encryption.js';
import { applyChartsArchive, workbookHasCharts } from './charts.js';
import { applyPivotsArchive, workbookHasPivots } from './pivots.js';
import { applyTablesArchive, workbookHasTables } from './tables.js';
import { applyExternalLinksArchive, workbookHasExternalLinks } from './external-links.js';
import { applyQueriesArchive, workbookHasQueries } from './queries.js';
import { applyCommentsArchive, workbookHasComments } from './comments.js';
import { applyDrawingsArchive, workbookHasDrawings } from './drawings.js';
import { applySheetRulesArchive, workbookHasSheetRules } from './rules.js';
import { applySparklinesArchive, workbookHasSparklines } from './sparklines.js';
import { applyRichTextArchive, workbookHasRichText } from './rich-text.js';
import { applyScriptsArchive, workbookHasScripts } from './scripts.js';
import { applySheetProtectionArchive, workbookHasSheetProtection } from './protection.js';
import { applyThreadedCommentsArchive, workbookHasThreadedComments } from './threaded-comments.js';
import { applySlicersArchive, workbookHasSlicers } from './slicers.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import { errorCodeOf } from './errors.js';
import { toFileFormula } from './formula-names.js';
import {
  MAX_DENSE_ROW_INDEX,
  decorationPlan,
  hyperlinksPlan,
  structurePlan,
  needsStyleExtras,
  patchWorkbookArchiveEntries,
  preservedPlan,
  preservedStylesPlan,
  relationshipsPlan,
  styleExtrasPlan,
  pageSetUpPrPlan,
  sheetNamespacePlan,
  tabColorPlan,
  workbookPartsPlan,
} from './ooxml.js';
import { normalizeSpreadsheetNewlines } from './xml-text.js';
import type {
  XlsxCell,
  XlsxCellStyle,
  XlsxDefinedName,
  XlsxProperties,
  XlsxSheetProps,
  XlsxWorkbook,
  XlsxWorksheet,
} from './xlsx-types.js';

/** Options of {@link writeWorkbook}. */
export interface WriteWorkbookOptions {
  /** Report receiving the degradations encountered while writing. */
  report?: CompatibilityReport;
  /** Optional password to encrypt the resulting `.xlsx` with ECMA-376 Agile Encryption (AES-256). */
  password?: string;
}

/** Border line styles the writer supports. */
const WRITABLE_BORDER_STYLES = new Set(['thin', 'medium']);

/** Alignment values the writer supports. */
const WRITABLE_HORIZONTAL = new Set(['left', 'center', 'right']);
const WRITABLE_VERTICAL = new Set(['top', 'middle', 'bottom']);

/** Maximum zero-based Excel column index (`XFD`). */
const MAX_COLUMN_INDEX = 16_383;

/**
 * Serializes a workbook to `.xlsx` bytes.
 *
 * @param model Workbook to write.
 * @param options Report receiving degradations.
 * @returns The file content.
 */
export async function writeWorkbook(model: WorkbookModel, options: WriteWorkbookOptions = {}): Promise<Uint8Array> {
  const report = options.report;
  const workbook: XlsxWorkbook = {
    SheetNames: [],
    Sheets: {},
    Workbook: {
      Sheets: [] as XlsxSheetProps[],
      Names: toDefinedNames(model),
      WBProps: { date1904: model.dateSystem === '1904' },
    },
  };

  const properties = toProperties(model);
  if (properties !== undefined) workbook.Props = properties;

  for (const sheet of model.sheets) {
    const worksheet = toWorksheet(sheet, model);
    workbook.Sheets[sheet.name] = worksheet;
    workbook.SheetNames.push(sheet.name);
    workbook.Workbook!.Sheets!.push({
      name: sheet.name,
      Hidden: sheet.visibility === 'visible' ? 0 : sheet.visibility === 'hidden' ? 1 : 2,
    });
  }

  const written = await write(workbook as never, {
    type: 'array',
    cellStyles: true,
    bookSST: true,
    compression: true,
  });
  if (!(written instanceof Uint8Array)) throw new Error('Workbook serialization did not return bytes');

  const decorations = decorationPlan(model);
  const styleExtras = styleExtrasPlan(model);
  const structure = structurePlan(model);
  const preserved = preservedPlan(model);
  const hyperlinks = hyperlinksPlan(model);
  const tabColors = tabColorPlan(model);
  const pageSetUpPr = pageSetUpPrPlan(model);
  const sheetNamespaces = sheetNamespacePlan(model);
  const preservedStyles = preservedStylesPlan(model);
  const relationships = relationshipsPlan(model);
  const workbookParts = workbookPartsPlan(model);
  let archive: Record<string, Uint8Array> | undefined;
  try {
    archive = safeUnzip(written);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    archive = undefined;
  }

  let archiveChanged = false;
  if (archive !== undefined) {
    archiveChanged = patchWorkbookArchiveEntries(archive, {
      decorations,
      styleExtras,
      structure,
      preserved,
      ...(hyperlinks.size === 0 ? {} : { hyperlinks }),
      tabColors,
      ...(pageSetUpPr.size === 0 ? {} : { pageSetUpPr }),
      ...(sheetNamespaces.size === 0 ? {} : { sheetNamespaces }),
      preservedStyles,
      preservedParts: model.preservedParts,
      relationships,
      ...(workbookParts === undefined ? {} : { workbookParts }),
      ...(model.preservedContentTypes === undefined
        ? {}
        : { preservedContentTypes: model.preservedContentTypes }),
      coreProperties: model.props,
      fullRecalculation: true,
    });
  }

  // Always report unapplied hybrid patches even when satellite modules also run.
  if (!archiveChanged && report !== undefined) {
    if (decorations.size > 0) reportDegradation(report, 'fontDecoration');
    if (styleExtras.size > 0) reportDegradation(report, 'cellStyles');
    if (structure.size > 0) reportDegradation(report, 'sheetStructure');
    if (preserved.size > 0) reportDegradation(report, 'preservedParts');
    if (tabColors.size > 0) reportDegradation(report, 'tabColor');
    if (preservedStyles.size > 0) reportDegradation(report, 'differentialStyles');
  }

  if (archive === undefined) {
    if (report !== undefined) {
      if (workbookHasCharts(model)) reportDegradation(report, 'charts');
      if (workbookHasDrawings(model)) reportDegradation(report, 'drawings');
      if (workbookHasPivots(model)) reportDegradation(report, 'pivotTables');
      if (workbookHasTables(model)) reportDegradation(report, 'tables');
      if (workbookHasComments(model)) reportDegradation(report, 'comments');
      if (workbookHasExternalLinks(model)) reportDegradation(report, 'externalLinks');
      if (workbookHasQueries(model)) reportDegradation(report, 'queries');
    }
    return written;
  }

  if (workbookHasCharts(model)) archiveChanged = applyChartsArchive(archive, model) || archiveChanged;
  if (workbookHasDrawings(model)) archiveChanged = applyDrawingsArchive(archive, model, report) || archiveChanged;
  if (workbookHasPivots(model)) archiveChanged = applyPivotsArchive(archive, model) || archiveChanged;
  if (workbookHasTables(model)) archiveChanged = applyTablesArchive(archive, model, report) || archiveChanged;
  if (workbookHasComments(model)) archiveChanged = applyCommentsArchive(archive, model, report) || archiveChanged;
  if (workbookHasExternalLinks(model)) archiveChanged = applyExternalLinksArchive(archive, model, report) || archiveChanged;
  if (workbookHasQueries(model)) archiveChanged = applyQueriesArchive(archive, model, report) || archiveChanged;
  if (workbookHasSheetRules(model)) archiveChanged = applySheetRulesArchive(archive, model) || archiveChanged;
  if (workbookHasSparklines(model)) archiveChanged = applySparklinesArchive(archive, model) || archiveChanged;
  if (workbookHasRichText(model)) archiveChanged = applyRichTextArchive(archive, model) || archiveChanged;
  if (workbookHasScripts(model)) archiveChanged = applyScriptsArchive(archive, model) || archiveChanged;
  if (workbookHasSheetProtection(model)) archiveChanged = applySheetProtectionArchive(archive, model) || archiveChanged;
  if (workbookHasThreadedComments(model)) {
    archiveChanged = applyThreadedCommentsArchive(archive, model) || archiveChanged;
  }
  if (workbookHasSlicers(model)) archiveChanged = applySlicersArchive(archive, model) || archiveChanged;
  const output = archiveChanged ? zipSync(archive, { level: 6 }) : written;
  if (options.password !== undefined && options.password.length > 0) {
    return encryptWorkbookBytes(output, options.password);
  }
  return output;
}

/**
 * Builds the worksheet record.
 *
 * @param sheet Worksheet to convert.
 * @param model Workbook owning the style table.
 * @returns The worksheet record.
 */
function toWorksheet(sheet: SheetModel, model: WorkbookModel): XlsxWorksheet {
  const worksheet: XlsxWorksheet = {};

  for (const [key, cell] of sheet.cells) {
    worksheet[key] = toXlsxCell(cell, model);
  }

  const used = usedExtent(sheet.cells, sheet.merges);
  if (used !== undefined) worksheet['!ref'] = formatRangeA1(used);

  if (sheet.merges.length > 0) {
    worksheet['!merges'] = sheet.merges.map((merge) => {
      const normalized = normalizeRange(merge);
      return {
        s: { r: normalized.start.row, c: normalized.start.col },
        e: { r: normalized.end.row, c: normalized.end.col },
      };
    });
  }

  if (sheet.autoFilter !== undefined) {
    worksheet['!autofilter'] = { ref: formatRangeA1(normalizeRange(sheet.autoFilter)) };
  }

  if (sheet.panes.frozenRows > 0 || sheet.panes.frozenCols > 0) {
    worksheet['!views'] = [
      { state: 'frozen', xSplit: sheet.panes.frozenCols, ySplit: sheet.panes.frozenRows },
    ];
  }

  if (sheet.colWidths.size > 0 || sheet.hiddenCols.size > 0) {
    let highest = -1;
    for (const index of sheet.colWidths.keys()) {
      if (Number.isInteger(index) && index >= 0 && index <= MAX_COLUMN_INDEX && index > highest) highest = index;
    }
    for (const index of sheet.hiddenCols) {
      if (Number.isInteger(index) && index >= 0 && index <= MAX_COLUMN_INDEX && index > highest) highest = index;
    }
    if (highest >= 0) {
      const columns: { width?: number; hidden?: boolean }[] = [];
      for (let index = 0; index <= highest; index += 1) {
        const width = sheet.colWidths.get(index);
        const hidden = sheet.hiddenCols.has(index);
        columns.push({ ...(width === undefined ? {} : { width }), ...(hidden ? { hidden: true } : {}) });
      }
      worksheet['!cols'] = columns;
    }
  }

  if (sheet.rowHeights.size > 0 || sheet.hiddenRows.size > 0) {
    // Only populate the dense `!rows` array below `MAX_DENSE_ROW_INDEX`; higher
    // indices are emitted sparsely by `applyStructure` without OOM or stack overflow.
    let highest = -1;
    for (const index of sheet.rowHeights.keys()) {
      if (Number.isInteger(index) && index >= 0 && index < MAX_DENSE_ROW_INDEX && index > highest) highest = index;
    }
    for (const index of sheet.hiddenRows) {
      if (Number.isInteger(index) && index >= 0 && index < MAX_DENSE_ROW_INDEX && index > highest) highest = index;
    }
    if (highest >= 0) {
      const rows: { hpt?: number; hidden?: boolean }[] = [];
      for (let index = 0; index <= highest; index += 1) {
        const height = sheet.rowHeights.get(index);
        const hidden = sheet.hiddenRows.has(index);
        rows.push({ ...(height === undefined ? {} : { hpt: height }), ...(hidden ? { hidden: true } : {}) });
      }
      worksheet['!rows'] = rows;
    }
  }

  return worksheet;
}

/**
 * Computes the extent the file should declare, covering cells and merges.
 *
 * @param cells Sparse cell storage.
 * @param merges Merged ranges.
 * @returns The extent, or `undefined` for an empty worksheet.
 */
function usedExtent(cells: Map<string, CellModel>, merges: readonly CellRange[]): CellRange | undefined {
  let start: { row: number; col: number } | undefined;
  let end: { row: number; col: number } | undefined;
  const include = (range: CellRange): void => {
    const normalized = normalizeRange(range);
    start = {
      row: start === undefined ? normalized.start.row : Math.min(start.row, normalized.start.row),
      col: start === undefined ? normalized.start.col : Math.min(start.col, normalized.start.col),
    };
    end = {
      row: end === undefined ? normalized.end.row : Math.max(end.row, normalized.end.row),
      col: end === undefined ? normalized.end.col : Math.max(end.col, normalized.end.col),
    };
  };

  for (const [key, cell] of cells) {
    if (cell.t === 'z' && cell.s === undefined && cell.z === undefined && cell.l === undefined) continue;
    const ref = /^([A-Z]+)(\d+)$/.exec(key);
    if (ref === null) continue;
    let col = 0;
    for (let index = 0; index < ref[1]!.length; index += 1) col = col * 26 + (ref[1]!.charCodeAt(index) - 64);
    include({ start: { row: Number(ref[2]) - 1, col: col - 1 }, end: { row: Number(ref[2]) - 1, col: col - 1 } });
  }
  for (const merge of merges) include(merge);

  return start === undefined || end === undefined ? undefined : { start, end };
}

/**
 * Converts a model cell to a file cell.
 *
 * @param cell Model cell.
 * @param model Workbook owning the style table.
 * @returns The file cell.
 */
function toXlsxCell(cell: CellModel, model: WorkbookModel): XlsxCell {
  // An uncached formula (`cell.v === undefined` or non-finite numeric) must be
  // written with `t: 'n'` and no `v` so `xlsx-format` omits `<v>` instead of
  // writing `<v>undefined</v>` or `<v>NaN</v>`.
  const validValue = typeof cell.v === 'number' && !Number.isFinite(cell.v) ? undefined : cell.v;
  const isUncachedFormula = cell.f !== undefined && validValue === undefined;
  const output: XlsxCell = {
    t: isUncachedFormula ? 'n' : cell.t === 'd' ? 'n' : cell.t,
  };
  if (cell.t === 'e' && typeof validValue === 'string') {
    output.v = errorCodeOf(validValue) ?? validValue;
  } else if (typeof validValue === 'string') {
    output.v = normalizeSpreadsheetNewlines(validValue);
  } else if (validValue !== undefined) {
    output.v = validValue;
  } else if (cell.t === 's' && cell.f === undefined) {
    output.v = '';
  }
  if (cell.f !== undefined) output.f = toFileFormula(normalizeSpreadsheetNewlines(cell.f));
  if (cell.F !== undefined) output.F = cell.F;
  if (cell.D === true) output.D = true;
  if (cell.z !== undefined) output.z = cell.z;

  const modelStyle = resolveStyle(model, cell.s);
  const style = toXlsxStyle(modelStyle) ?? styleCarrier(modelStyle);
  if (style !== undefined) output.s = style;
  return output;
}

/** Colour Excel itself writes beside `<i/>`, `<u/>`, and `<strike/>`. */
const DEFAULT_TEXT_COLOR = 'FF000000';

/**
 * Gives a cell that holds nothing but a decoration a style the library keeps.
 *
 * @param style Model style of the cell.
 * @returns A minimal style, or `undefined` when the cell needs no carrier.
 */
function decorationCarrier(style: CellStyleModel): XlsxCellStyle | undefined {
  const font = style.font;
  if (font === undefined) return undefined;
  const decorated =
    font.italic === true ||
    font.underline === true ||
    font.strike === true ||
    font.vertAlign !== undefined ||
    font.colorTheme !== undefined;
  return decorated ? { font: { color: { rgb: DEFAULT_TEXT_COLOR } } } : undefined;
}

/**
 * Gives a cell whose whole style the library refuses something it will keep.
 *
 * @param style Model style of the cell.
 * @returns A minimal carrier, or `undefined` when the cell needs none.
 */
function styleCarrier(style: CellStyleModel): XlsxCellStyle | undefined {
  const decorated = decorationCarrier(style);
  if (decorated !== undefined) return decorated;
  return needsStyleExtras(style) ? { font: { color: { rgb: DEFAULT_TEXT_COLOR } } } : undefined;
}

/**
 * Converts a model style to a file style record.
 *
 * @param style Model style.
 * @returns The file style, or `undefined` when the style carries nothing the
 *   writer can express.
 */
function toXlsxStyle(style: CellStyleModel): XlsxCellStyle | undefined {
  const output: XlsxCellStyle = {};

  if (style.font !== undefined) {
    const font: NonNullable<XlsxCellStyle['font']> = {};
    if (style.font.name !== undefined) font.name = style.font.name;
    if (style.font.size !== undefined) font.size = style.font.size;
    if (style.font.bold !== undefined) font.bold = style.font.bold;
    if (style.font.color !== undefined) font.color = { rgb: style.font.color };
    if (Object.keys(font).length > 0) output.font = font;
  }

  if (style.fill?.fgColor !== undefined && (style.fill.pattern === undefined || style.fill.pattern === 'solid')) {
    output.fill = { patternType: 'solid', fgColor: { rgb: style.fill.fgColor } };
  }

  if (style.border !== undefined) {
    const border: NonNullable<XlsxCellStyle['border']> = {};
    for (const [side, edge] of [
      ['top', style.border.top],
      ['right', style.border.right],
      ['bottom', style.border.bottom],
      ['left', style.border.left],
    ] as const) {
      if (edge?.style === undefined || !WRITABLE_BORDER_STYLES.has(edge.style)) continue;
      border[side] = {
        style: edge.style as 'thin' | 'medium',
        ...(edge.color === undefined ? {} : { color: { rgb: edge.color } }),
      };
    }
    if (Object.keys(border).length > 0) output.border = border;
  }

  if (style.alignment !== undefined) {
    const alignment: NonNullable<XlsxCellStyle['alignment']> = {};
    if (style.alignment.horizontal !== undefined && WRITABLE_HORIZONTAL.has(style.alignment.horizontal)) {
      alignment.horizontal = style.alignment.horizontal;
    }
    if (style.alignment.vertical !== undefined && WRITABLE_VERTICAL.has(style.alignment.vertical)) {
      alignment.vertical = style.alignment.vertical;
    }
    if (style.alignment.wrapText !== undefined) alignment.wrapText = style.alignment.wrapText;
    if (Object.keys(alignment).length > 0) output.alignment = alignment;
  }

  if (style.numFmt !== undefined && style.numFmt !== '') output.numFmt = style.numFmt;

  return Object.keys(output).length === 0 ? undefined : output;
}

/**
 * Builds the defined-name records.
 *
 * @param model Workbook to convert.
 * @returns File-level defined names.
 */
function toDefinedNames(model: WorkbookModel): XlsxDefinedName[] {
  return model.definedNames.map((name) => {
    const sheetIndex = name.sheetId === undefined ? -1 : model.sheets.findIndex((sheet) => sheet.id === name.sheetId);
    return {
      Name: name.name,
      Ref: toFileFormula(normalizeSpreadsheetNewlines(name.refersTo)),
      ...(sheetIndex < 0 ? {} : { Sheet: sheetIndex }),
      ...(name.hidden === true ? { Hidden: true } : {}),
    };
  });
}

/**
 * Builds the document-property record.
 *
 * @param model Workbook to convert.
 * @returns Properties, or `undefined` when the model carries none.
 */
function toProperties(model: WorkbookModel): XlsxProperties | undefined {
  const props = model.props;
  const output: XlsxProperties = {};
  if (props.title !== undefined) output.Title = props.title;
  if (props.subject !== undefined) output.Subject = props.subject;
  if (props.creator !== undefined) output.Creator = props.creator;
  if (props.lastModifiedBy !== undefined) output.LastModifiedBy = props.lastModifiedBy;
  if (props.keywords !== undefined) output.Keywords = props.keywords;
  if (props.description !== undefined) output.Description = props.description;
  return Object.keys(output).length === 0 ? undefined : output;
}
