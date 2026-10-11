/**
 * Writing the document model to `.xlsx`.
 *
 * The output is built from the model alone, so what a file contains after a save
 * is exactly what the model holds. Anything the writer cannot express is recorded
 * as a degradation in the report rather than dropped in silence.
 */

import {
  formatRangeA1,
  getUsedRange,
  normalizeRange,
  resolveStyle,
  type CellModel,
  type CellRange,
  type CellStyleModel,
  type WorkbookModel,
} from '@cellforge/model';
// eslint-disable-next-line no-restricted-imports -- the only entry point the library exposes
import { write } from 'xlsx-format';

import { reportDegradation, type CompatibilityReport } from './report.js';
import { errorCodeOf } from './errors.js';
import { decorationPlan, patchWorkbookArchive } from './ooxml.js';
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
}

/** Border line styles the writer supports. */
const WRITABLE_BORDER_STYLES = new Set(['thin', 'medium']);

/** Alignment values the writer supports. */
const WRITABLE_HORIZONTAL = new Set(['left', 'center', 'right']);
const WRITABLE_VERTICAL = new Set(['top', 'middle', 'bottom']);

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
    const worksheet = toWorksheet(sheet.cells, sheet.merges, sheet.panes, sheet.colWidths, sheet.rowHeights, sheet.hiddenCols, sheet.hiddenRows, model, report);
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
  const decorated = patchWorkbookArchive(written, { decorations, fullRecalculation: true });
  if (decorated !== undefined) return decorated;

  // The formula markers are the one patch that must not be skipped in silence:
  // a reader that trusts the cached values would show a stale result.
  if (report !== undefined && decorations.size > 0) {
    reportDegradation(
      report,
      'fontDecoration',
      'L’italique, le souligné et le barré n’ont pas pu être réécrits dans ce fichier.',
    );
  }
  return written;
}

/**
 * Builds the worksheet record.
 *
 * @param cells Sparse cell storage.
 * @param merges Merged ranges.
 * @param panes Frozen pane counts.
 * @param colWidths Column widths in character units.
 * @param rowHeights Row heights in points.
 * @param hiddenCols Hidden column indices.
 * @param hiddenRows Hidden row indices.
 * @param model Workbook owning the style table.
 * @param report Report receiving degradations.
 * @returns The worksheet record.
 */
function toWorksheet(
  cells: Map<string, CellModel>,
  merges: readonly CellRange[],
  panes: { frozenRows: number; frozenCols: number },
  colWidths: Map<number, number>,
  rowHeights: Map<number, number>,
  hiddenCols: Set<number>,
  hiddenRows: Set<number>,
  model: WorkbookModel,
  report: CompatibilityReport | undefined,
): XlsxWorksheet {
  const worksheet: XlsxWorksheet = {};

  for (const [key, cell] of cells) {
    worksheet[key] = toXlsxCell(cell, model, report);
  }

  const used = usedExtent(cells, merges);
  if (used !== undefined) worksheet['!ref'] = formatRangeA1(used);

  if (merges.length > 0) {
    worksheet['!merges'] = merges.map((merge) => {
      const normalized = normalizeRange(merge);
      return {
        s: { r: normalized.start.row, c: normalized.start.col },
        e: { r: normalized.end.row, c: normalized.end.col },
      };
    });
  }

  if (panes.frozenRows > 0 || panes.frozenCols > 0) {
    worksheet['!views'] = [
      { state: 'frozen', xSplit: panes.frozenCols, ySplit: panes.frozenRows },
    ];
  }

  if (colWidths.size > 0 || hiddenCols.size > 0) {
    const highest = Math.max(...colWidths.keys(), ...hiddenCols, -1);
    const columns: { width?: number; hidden?: boolean }[] = [];
    for (let index = 0; index <= highest; index += 1) {
      const width = colWidths.get(index);
      const hidden = hiddenCols.has(index);
      columns.push({ ...(width === undefined ? {} : { width }), ...(hidden ? { hidden: true } : {}) });
    }
    worksheet['!cols'] = columns;
  }

  if (rowHeights.size > 0 || hiddenRows.size > 0) {
    const highest = Math.max(...rowHeights.keys(), ...hiddenRows, -1);
    const rows: { hpt?: number; hidden?: boolean }[] = [];
    for (let index = 0; index <= highest; index += 1) {
      const height = rowHeights.get(index);
      const hidden = hiddenRows.has(index);
      rows.push({ ...(height === undefined ? {} : { hpt: height }), ...(hidden ? { hidden: true } : {}) });
    }
    worksheet['!rows'] = rows;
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
    if (cell.t === 'z' && cell.s === undefined && cell.z === undefined) continue;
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
 * A serial date is written as a number, which is how Excel itself stores dates;
 * the number format is what turns it back into a date on screen.
 *
 * @param cell Model cell.
 * @param model Workbook owning the style table.
 * @param report Report receiving degradations.
 * @returns The file cell.
 */
function toXlsxCell(cell: CellModel, model: WorkbookModel, report: CompatibilityReport | undefined): XlsxCell {
  const output: XlsxCell = { t: cell.t === 'd' ? 'n' : cell.t };
  if (cell.t === 'e' && typeof cell.v === 'string') {
    const code = errorCodeOf(cell.v);
    if (code === undefined && report !== undefined) {
      reportDegradation(
        report,
        'modernErrors',
        `L’erreur ${cell.v} n’a pas de code dans le format de fichier et est écrite comme du texte.`,
      );
    }
    output.v = code ?? cell.v;
  } else if (cell.v !== undefined) {
    output.v = cell.v;
  }
  if (cell.f !== undefined) output.f = cell.f;
  if (cell.F !== undefined) output.F = cell.F;
  if (cell.D === true) output.D = true;
  if (cell.z !== undefined) output.z = cell.z;

  const modelStyle = resolveStyle(model, cell.s);
  const style = toXlsxStyle(modelStyle, report) ?? decorationCarrier(modelStyle);
  if (style !== undefined) output.s = style;
  return output;
}

/** Colour Excel itself writes beside `<i/>`, `<u/>`, and `<strike/>`. */
const DEFAULT_TEXT_COLOR = 'FF000000';

/**
 * Gives a cell that holds nothing but a decoration a style the library keeps.
 *
 * The library drops a styled cell whose style it cannot express — and italic,
 * underline, and strikethrough are exactly that — so the cell would never reach
 * the sheet part and the decoration would have nowhere to attach. Stating the
 * default text colour, which is what Excel writes next to a decorated font, is
 * enough to carry the cell through; {@link applyFontDecorations} then adds the
 * decoration itself.
 *
 * @param style Model style of the cell.
 * @returns A minimal style, or `undefined` when the cell needs no carrier.
 */
function decorationCarrier(style: CellStyleModel): XlsxCellStyle | undefined {
  const font = style.font;
  if (font === undefined) return undefined;
  const decorated = font.italic === true || font.underline === true || font.strike === true;
  return decorated ? { font: { color: { rgb: DEFAULT_TEXT_COLOR } } } : undefined;
}

/**
 * Converts a model style to a file style record.
 *
 * Italic, underline, and strikethrough are left out on purpose: the library
 * cannot carry them, and {@link applyFontDecorations} adds them to the archive
 * afterwards, once the style indices exist.
 *
 * @param style Model style.
 * @param report Report receiving degradations.
 * @returns The file style, or `undefined` when the style carries nothing the
 *   writer can express.
 */
function toXlsxStyle(style: CellStyleModel, report: CompatibilityReport | undefined): XlsxCellStyle | undefined {
  const output: XlsxCellStyle = {};

  if (style.font !== undefined) {
    const font: NonNullable<XlsxCellStyle['font']> = {};
    if (style.font.name !== undefined) font.name = style.font.name;
    if (style.font.size !== undefined) font.size = style.font.size;
    if (style.font.bold !== undefined) font.bold = style.font.bold;
    if (style.font.color !== undefined) font.color = { rgb: style.font.color };
    if (Object.keys(font).length > 0) output.font = font;
  }

  if (style.fill?.fgColor !== undefined) {
    if (style.fill.pattern !== undefined && style.fill.pattern !== 'solid') {
      if (report !== undefined) {
        reportDegradation(report, 'fillPatterns', 'Les remplissages autres qu’uni sont ramenés à un aplat.');
      }
    }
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
      if (edge?.style === undefined) continue;
      if (!WRITABLE_BORDER_STYLES.has(edge.style) && report !== undefined) {
        reportDegradation(
          report,
          'borderStyles',
          'Les styles de bordure autres que fin et moyen sont ramenés à un trait fin.',
        );
      }
      border[side] = {
        style: WRITABLE_BORDER_STYLES.has(edge.style) ? (edge.style as 'thin' | 'medium') : 'thin',
        ...(edge.color === undefined ? {} : { color: { rgb: edge.color } }),
      };
    }
    if (Object.keys(border).length > 0) output.border = border;
  }

  if (style.alignment !== undefined) {
    const alignment: NonNullable<XlsxCellStyle['alignment']> = {};
    if (style.alignment.horizontal !== undefined) {
      if (WRITABLE_HORIZONTAL.has(style.alignment.horizontal)) alignment.horizontal = style.alignment.horizontal;
      else if (report !== undefined) {
        reportDegradation(report, 'alignment', 'Certains alignements horizontaux sont ramenés à l’alignement par défaut.');
      }
    }
    if (style.alignment.vertical !== undefined) {
      if (WRITABLE_VERTICAL.has(style.alignment.vertical)) alignment.vertical = style.alignment.vertical;
      else if (report !== undefined) {
        reportDegradation(report, 'alignment', 'Certains alignements verticaux sont ramenés à l’alignement par défaut.');
      }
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
      Ref: name.refersTo,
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

/** Exposed so the application can size a new document from an existing one. */
export { getUsedRange };
