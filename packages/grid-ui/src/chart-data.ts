/**
 * Resolves chart series against the live sheet so a paint always shows current values.
 */

import {
  formatRangeA1,
  normalizeRange,
  parseRange,
  quoteSheetName,
  toCellKey,
  type CellRange,
  type ChartModel,
  type ChartSeriesModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

/** One resolved series ready to paint. */
export interface ResolvedSeries {
  title: string;
  categories: string[];
  values: number[];
  /** Scatter / bubble X values, when present. */
  xValues?: number[];
  /** Bubble sizes, when present. */
  sizes?: number[];
}

/**
 * Resolves every series of a chart against the workbook.
 *
 * @param workbook Document holding the cells.
 * @param sheet Sheet the chart sits on (used when a formula omits the sheet name).
 * @param chart Chart to resolve.
 * @returns Series with concrete categories and numbers.
 */
export function resolveChartData(workbook: WorkbookModel, sheet: SheetModel, chart: ChartModel): ResolvedSeries[] {
  return chart.series.map((series, index) => resolveSeries(workbook, sheet, series, index));
}

function resolveSeries(
  workbook: WorkbookModel,
  sheet: SheetModel,
  series: ChartSeriesModel,
  index: number,
): ResolvedSeries {
  const values = numericValues(workbook, sheet, series.values);
  const categories =
    series.categories === undefined
      ? values.map((_, offset) => String(offset + 1))
      : textValues(workbook, sheet, series.categories);
  const xValues = series.xValues === undefined ? undefined : numericValues(workbook, sheet, series.xValues);
  const sizes = series.sizes === undefined ? undefined : numericValues(workbook, sheet, series.sizes);
  const title =
    series.title === undefined || series.title === ''
      ? `S${index + 1}`
      : looksLikeReference(series.title)
        ? textValues(workbook, sheet, series.title)[0] ?? series.title
        : series.title;
  return {
    title,
    categories: categories.length >= values.length ? categories : values.map((_, offset) => categories[offset] ?? String(offset + 1)),
    values,
    ...(xValues === undefined ? {} : { xValues }),
    ...(sizes === undefined ? {} : { sizes }),
  };
}

function looksLikeReference(text: string): boolean {
  const trimmed = text.replace(/^=/, '').trim();
  if (trimmed === '' || !/[!$:]/.test(trimmed)) return false;
  const bang = trimmed.lastIndexOf('!');
  const a1 = (bang >= 0 ? trimmed.slice(bang + 1) : trimmed).replace(/\$/g, '');
  return parseRange(a1) !== undefined;
}

/**
 * Parses an A1 range that may carry a leading `=`, `$` anchors, or a sheet prefix.
 *
 * @param input User-entered or formula-encoded range.
 * @returns The parsed range and optional unquoted sheet name, or `undefined`.
 */
export function parseChartRange(
  input: string,
): { sheetName?: string; range: CellRange } | undefined {
  const cleaned = input.replace(/^=/, '').trim();
  if (cleaned === '') return undefined;
  const bang = cleaned.lastIndexOf('!');
  let sheetName: string | undefined;
  let a1 = cleaned;
  if (bang >= 0) {
    sheetName = cleaned.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
    a1 = cleaned.slice(bang + 1);
  }
  const range = parseRange(a1.replace(/\$/g, ''));
  if (range === undefined) return undefined;
  return sheetName === undefined ? { range } : { sheetName, range };
}

/**
 * Reconstructs the bounding A1 data range covering a chart's categories, series,
 * and header row, suitable for prefilling the edit dialog.
 *
 * @param workbook Owning workbook.
 * @param fallback Sheet the chart sits on.
 * @param chart Chart being edited.
 * @returns A range string (sheet-qualified only when pointing at another sheet).
 */
export function chartDataRangeA1(
  workbook: WorkbookModel,
  fallback: SheetModel,
  chart: ChartModel,
): string {
  let minRow = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  let minCol = Number.POSITIVE_INFINITY;
  let maxCol = -1;
  let sheetName: string | undefined;
  let sourceSheet: SheetModel | undefined;
  const valueColumns: { col: number; title: string }[] = [];

  const include = (formula: string | undefined): CellRange | undefined => {
    if (formula === undefined || formula === '') return undefined;
    const parsed = parseChartRange(formula);
    if (parsed === undefined) return undefined;
    const normalized = normalizeRange(parsed.range);
    minRow = Math.min(minRow, normalized.start.row);
    maxRow = Math.max(maxRow, normalized.end.row);
    minCol = Math.min(minCol, normalized.start.col);
    maxCol = Math.max(maxCol, normalized.end.col);
    if (parsed.sheetName !== undefined && sheetName === undefined) {
      sheetName = parsed.sheetName;
      const lower = parsed.sheetName.toLowerCase();
      sourceSheet = workbook.sheets.find((entry) => entry.name.toLowerCase() === lower);
    }
    return normalized;
  };

  for (const series of chart.series) {
    include(series.categories);
    include(series.xValues);
    const values = include(series.values);
    include(series.sizes);
    if (series.title !== undefined && series.title !== '') {
      if (looksLikeReference(series.title)) {
        include(series.title);
      } else if (values !== undefined) {
        valueColumns.push({ col: values.start.col, title: series.title });
      }
    }
  }

  if (maxRow < 0 || maxCol < 0) return chart.series[0]?.values ?? '';

  const targetSheet = sourceSheet ?? fallback;
  if (minRow > 0 && valueColumns.length > 0) {
    const hasHeaderRow = valueColumns.some((entry) => {
      const header = targetSheet.cells.get(toCellKey({ row: minRow - 1, col: entry.col }));
      return header?.t === 's' && header.v === entry.title;
    });
    if (hasHeaderRow) minRow -= 1;
  }

  const combined = formatRangeA1({
    start: { row: minRow, col: minCol },
    end: { row: maxRow, col: maxCol },
  });
  if (sheetName !== undefined && sheetName.toLowerCase() !== fallback.name.toLowerCase()) {
    return `${quoteSheetName(sheetName)}!${combined}`;
  }
  return combined;
}

function textValues(workbook: WorkbookModel, fallback: SheetModel, formula: string): string[] {
  return cellsOf(workbook, fallback, formula).map((cell) => {
    if (cell === undefined || cell.v === null || cell.v === undefined) return '';
    return String(cell.v);
  });
}

function numericValues(workbook: WorkbookModel, fallback: SheetModel, formula: string): number[] {
  return cellsOf(workbook, fallback, formula).map((cell) => {
    if (cell === undefined || typeof cell.v !== 'number') return 0;
    return cell.v;
  });
}

function cellsOf(workbook: WorkbookModel, fallback: SheetModel, formula: string) {
  const { sheet, range } = parseFormulaRange(workbook, fallback, formula);
  if (sheet === undefined || range === undefined) return [];
  const cells = [];
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    for (let col = range.start.col; col <= range.end.col; col += 1) {
      cells.push(sheet.cells.get(toCellKey({ row, col })));
    }
  }
  return cells;
}

function parseFormulaRange(
  workbook: WorkbookModel,
  fallback: SheetModel,
  formula: string,
): { sheet: SheetModel | undefined; range: CellRange | undefined } {
  const parsed = parseChartRange(formula);
  if (parsed === undefined) return { sheet: undefined, range: undefined };
  if (parsed.sheetName === undefined) return { sheet: fallback, range: parsed.range };
  const lower = parsed.sheetName.toLowerCase();
  const sheet = workbook.sheets.find((entry) => entry.name.toLowerCase() === lower);
  return { sheet, range: parsed.range };
}
