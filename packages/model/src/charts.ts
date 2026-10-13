/**
 * Chart helpers that do not depend on OOXML.
 *
 * Building a chart from a selected range, cloning one, and allocating ids live
 * here so the grid and the file layer share one definition of what a chart is.
 */

import {
  columnIndexToName,
  formatRangeA1,
  normalizeRange,
  parseRange,
  quoteSheetName,
  toCellKey,
  type CellRange,
} from './address.js';
import type {
  ChartAnchorModel,
  ChartLegendPosition,
  ChartModel,
  ChartSeriesModel,
  ChartType,
  SheetModel,
} from './types.js';

let chartIdCounter = 0;

/**
 * Allocates a chart identifier unique for this process.
 *
 * @returns A fresh id.
 */
export function nextChartId(): string {
  chartIdCounter += 1;
  return `chart-${chartIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/** Default size of a newly inserted chart, in EMU (about 5.9″ × 3″). */
export const DEFAULT_CHART_EXTENT = { cx: 5_400_000, cy: 2_743_200 };

/** Chart kinds the application can create. */
export const EDITABLE_CHART_TYPES: readonly ChartType[] = [
  'col',
  'bar',
  'line',
  'pie',
  'doughnut',
  'area',
  'scatter',
];

/**
 * Copies a chart so later edits cannot reach the original.
 *
 * @param chart Chart to copy.
 * @returns A structurally independent copy.
 */
export function cloneChart(chart: ChartModel): ChartModel {
  return {
    ...chart,
    series: chart.series.map((series) => ({ ...series })),
    anchor: {
      ...chart.anchor,
      from: { ...chart.anchor.from },
      ...(chart.anchor.to === undefined ? {} : { to: { ...chart.anchor.to } }),
      ...(chart.anchor.ext === undefined ? {} : { ext: { ...chart.anchor.ext } }),
    },
  };
}

/**
 * Builds series from a rectangular selection.
 *
 * Layout follows Excel's default: the first row holds series titles when it is
 * text, the first column holds categories (or X values for a scatter), and the
 * remaining columns are value series. A single-column range becomes one series
 * with synthetic categories.
 *
 * @param sheet Worksheet that owns the cells.
 * @param range Selected range.
 * @param type Chart kind, which changes how scatter reads the columns.
 * @returns Series ready to put on a {@link ChartModel}.
 */
export function seriesFromRange(sheet: SheetModel, range: CellRange, type: ChartType): ChartSeriesModel[] {
  const normalized = normalizeRange(range);
  const sheetPrefix = `${quoteSheetName(sheet.name)}!`;
  const start = normalized.start;
  const end = normalized.end;
  const rowCount = end.row - start.row + 1;
  const colCount = end.col - start.col + 1;

  if (type === 'scatter') {
    if (colCount < 2 || rowCount < 1) {
      return [{ values: `${sheetPrefix}${formatRangeA1(normalized)}` }];
    }
    const header = sheet.cells.get(toCellKey({ row: start.row, col: start.col + 1 }));
    const hasTitle = header !== undefined && header.t === 's';
    const dataStart = hasTitle ? start.row + 1 : start.row;
    if (dataStart > end.row) {
      return [{ values: `${sheetPrefix}${formatRangeA1(normalized)}` }];
    }
    const xRef = `${sheetPrefix}$${columnIndexToName(start.col)}$${dataStart + 1}:$${columnIndexToName(start.col)}$${end.row + 1}`;
    const series: ChartSeriesModel[] = [];
    for (let col = start.col + 1; col <= end.col; col += 1) {
      const titleCell = hasTitle ? sheet.cells.get(toCellKey({ row: start.row, col })) : undefined;
      const yRef = `${sheetPrefix}$${columnIndexToName(col)}$${dataStart + 1}:$${columnIndexToName(col)}$${end.row + 1}`;
      series.push({
        ...(titleCell?.t === 's' && typeof titleCell.v === 'string' ? { title: titleCell.v } : {}),
        xValues: xRef,
        values: yRef,
      });
    }
    return series;
  }

  if (colCount === 1) {
    return [{ values: `${sheetPrefix}${formatRangeA1(normalized)}` }];
  }

  const first = sheet.cells.get(toCellKey({ row: start.row, col: start.col + 1 }));
  const hasHeaderRow = first !== undefined && (first.t === 's' || first.t === 'z');
  const firstColCell = sheet.cells.get(
    toCellKey({ row: start.row + (hasHeaderRow ? 1 : 0), col: start.col }),
  );
  const hasCategories = firstColCell !== undefined;
  const dataStartRow = hasHeaderRow ? start.row + 1 : start.row;
  const valueStartCol = hasCategories ? start.col + 1 : start.col;
  if (dataStartRow > end.row || valueStartCol > end.col) {
    return [{ values: `${sheetPrefix}${formatRangeA1(normalized)}` }];
  }

  const categories = hasCategories
    ? `${sheetPrefix}$${columnIndexToName(start.col)}$${dataStartRow + 1}:$${columnIndexToName(start.col)}$${end.row + 1}`
    : undefined;

  const series: ChartSeriesModel[] = [];
  for (let col = valueStartCol; col <= end.col; col += 1) {
    const titleCell = hasHeaderRow ? sheet.cells.get(toCellKey({ row: start.row, col })) : undefined;
    series.push({
      ...(titleCell?.t === 's' && typeof titleCell.v === 'string' ? { title: titleCell.v } : {}),
      ...(categories === undefined ? {} : { categories }),
      values: `${sheetPrefix}$${columnIndexToName(col)}$${dataStartRow + 1}:$${columnIndexToName(col)}$${end.row + 1}`,
    });
  }
  return series;
}

/**
 * Builds a chart ready to insert on a sheet.
 *
 * @param sheet Worksheet that will own the chart.
 * @param options Type, optional title, legend, and the data range.
 * @returns The new chart model.
 */
export function createChart(
  sheet: SheetModel,
  options: {
    type: ChartType;
    title?: string;
    showLegend?: boolean;
    legendPosition?: ChartLegendPosition;
    dataRange: CellRange | string;
    anchor?: ChartAnchorModel;
  },
): ChartModel {
  const range =
    typeof options.dataRange === 'string' ? parseRange(options.dataRange) : normalizeRange(options.dataRange);
  if (range === undefined) throw new Error('A chart needs a data range');
  const series = seriesFromRange(sheet, range, options.type);
  const fromCol = normalizeRange(range).end.col + 2;
  return {
    id: nextChartId(),
    type: options.type,
    ...(options.title === undefined || options.title === '' ? {} : { title: options.title }),
    showLegend: options.showLegend ?? true,
    legendPosition: options.legendPosition ?? 'r',
    series,
    editable: true,
    anchor:
      options.anchor ??
      ({
        kind: 'oneCell',
        from: { col: Math.max(0, fromCol), row: normalizeRange(range).start.row, colOff: 0, rowOff: 0 },
        ext: { ...DEFAULT_CHART_EXTENT },
      } satisfies ChartAnchorModel),
  };
}

/**
 * Adds a chart to a worksheet.
 *
 * @param sheet Worksheet to edit.
 * @param chart Chart to append.
 */
export function addChart(sheet: SheetModel, chart: ChartModel): void {
  if (sheet.charts === undefined) sheet.charts = [];
  sheet.charts.push(chart);
}

/**
 * Replaces a chart on a worksheet by id.
 *
 * @param sheet Worksheet to edit.
 * @param chart Chart that replaces the previous one with the same id.
 * @returns `true` when a chart was replaced.
 */
export function updateChart(sheet: SheetModel, chart: ChartModel): boolean {
  if (sheet.charts === undefined) return false;
  const index = sheet.charts.findIndex((entry) => entry.id === chart.id);
  if (index < 0) return false;
  sheet.charts[index] = chart;
  return true;
}

/**
 * Removes a chart by id.
 *
 * @param sheet Worksheet to edit.
 * @param chartId Identity of the chart to drop.
 * @returns `true` when a chart was removed.
 */
export function removeChart(sheet: SheetModel, chartId: string): boolean {
  if (sheet.charts === undefined) return false;
  const next = sheet.charts.filter((entry) => entry.id !== chartId);
  if (next.length === sheet.charts.length) return false;
  sheet.charts = next.length === 0 ? undefined : next;
  return true;
}
