/**
 * Resolves chart series against the live sheet so a paint always shows current values.
 */

import {
  parseRange,
  toCellKey,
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
  return /[!$]/.test(text) || /^'?[^']+'?!?[A-Za-z]+\d/.test(text) || /^[A-Za-z]+\d/.test(text);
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

function parseFormulaRange(workbook: WorkbookModel, fallback: SheetModel, formula: string) {
  const cleaned = formula.replace(/^=/, '').trim();
  const bang = cleaned.lastIndexOf('!');
  let sheet = fallback;
  let a1 = cleaned;
  if (bang >= 0) {
    const rawName = cleaned.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'");
    sheet = workbook.sheets.find((entry) => entry.name === rawName) ?? fallback;
    a1 = cleaned.slice(bang + 1);
  }
  return { sheet, range: parseRange(a1.replace(/\$/g, '')) };
}
