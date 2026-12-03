/**
 * Chart helpers that do not depend on OOXML.
 *
 * Building a chart from a selected range, cloning one, and allocating ids live
 * here so the grid and the file layer share one definition of what a chart is.
 */

import {
  MAX_COLUMN_INDEX,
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
  ChartGrouping,
  ChartLegendPosition,
  ChartModel,
  ChartSeriesModel,
  ChartType,
  ChartView3DModel,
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
  'radar',
  'bubble',
  'surface',
];

/** Chart kinds that have a 3D variant (`view3D` on the chart). */
const VIEW_3D_TYPES: readonly ChartType[] = ['col', 'bar', 'line', 'area', 'pie', 'surface'];

/**
 * Tells whether a chart kind can be drawn and written as a 3D chart.
 *
 * @param type Chart kind.
 * @returns `true` for column, bar, line, area, pie and surface.
 */
export function supportsView3D(type: ChartType): boolean {
  return VIEW_3D_TYPES.includes(type);
}

/**
 * Camera Excel uses by default for the 3D variant of a kind.
 *
 * @param type Chart kind.
 * @returns A fresh {@link ChartView3DModel}.
 */
export function defaultView3D(type: ChartType): ChartView3DModel {
  if (type === 'pie') return { rotX: 30, rotY: 0, rightAngleAxes: false, perspective: 30 };
  if (type === 'surface') return { rotX: 15, rotY: 20, rightAngleAxes: false, perspective: 30 };
  return { rotX: 15, rotY: 20, rightAngleAxes: true };
}

function cloneAnchor(anchor: ChartAnchorModel): ChartAnchorModel {
  return {
    ...anchor,
    from: { ...anchor.from },
    ...(anchor.to === undefined ? {} : { to: { ...anchor.to } }),
    ...(anchor.ext === undefined ? {} : { ext: { ...anchor.ext } }),
  };
}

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
    ...(chart.view3D === undefined ? {} : { view3D: { ...chart.view3D } }),
    anchor: cloneAnchor(chart.anchor),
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
  const colCount = end.col - start.col + 1;

  if (type === 'scatter') {
    if (colCount < 2) {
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

  if (type === 'bubble') {
    // X, then (Y, size) pairs. A lone Y without a size reuses itself as the size.
    const column = (col: number, firstRow: number): string =>
      `${sheetPrefix}$${columnIndexToName(col)}$${firstRow + 1}:$${columnIndexToName(col)}$${end.row + 1}`;
    if (colCount < 2) {
      const only = `${sheetPrefix}${formatRangeA1(normalized)}`;
      return [{ values: only, sizes: only }];
    }
    const header = sheet.cells.get(toCellKey({ row: start.row, col: start.col + 1 }));
    const hasTitle = header !== undefined && header.t === 's';
    const dataStart = hasTitle ? start.row + 1 : start.row;
    if (dataStart > end.row) {
      const whole = `${sheetPrefix}${formatRangeA1(normalized)}`;
      return [{ values: whole, sizes: whole }];
    }
    const result: ChartSeriesModel[] = [];
    for (let col = start.col + 1; col <= end.col; col += 2) {
      const titleCell = hasTitle ? sheet.cells.get(toCellKey({ row: start.row, col })) : undefined;
      const yRef = column(col, dataStart);
      result.push({
        ...(titleCell?.t === 's' && typeof titleCell.v === 'string' ? { title: titleCell.v } : {}),
        xValues: column(start.col, dataStart),
        values: yRef,
        sizes: col + 1 <= end.col ? column(col + 1, dataStart) : yRef,
      });
    }
    return result;
  }

  if (colCount === 1) {
    return [{ values: `${sheetPrefix}${formatRangeA1(normalized)}` }];
  }

  const first = sheet.cells.get(toCellKey({ row: start.row, col: start.col + 1 }));
  const hasHeaderRow = first !== undefined && first.t === 's';
  const dataStartRow = hasHeaderRow ? start.row + 1 : start.row;
  if (dataStartRow > end.row) {
    return [{ values: `${sheetPrefix}${formatRangeA1(normalized)}` }];
  }
  const firstColCell = sheet.cells.get(toCellKey({ row: dataStartRow, col: start.col }));
  const hasCategories = firstColCell !== undefined && firstColCell.t !== 'z';
  const valueStartCol = hasCategories ? start.col + 1 : start.col;
  if (valueStartCol > end.col) {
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
    grouping?: ChartGrouping;
    showDataLabels?: boolean;
    trendline?: boolean;
    title?: string;
    showLegend?: boolean;
    legendPosition?: ChartLegendPosition;
    dataRange: CellRange | string;
    anchor?: ChartAnchorModel;
    /** `true` for the kind's default 3D camera, or an explicit camera. Ignored when the kind has no 3D variant. */
    view3D?: boolean | ChartView3DModel;
    /** Radar only: filled polygons. */
    radarFilled?: boolean;
  },
): ChartModel {
  const range =
    typeof options.dataRange === 'string' ? parseRange(options.dataRange) : normalizeRange(options.dataRange);
  if (range === undefined) throw new Error('A chart needs a data range');
  const normalized = normalizeRange(range);
  const series = seriesFromRange(sheet, normalized, options.type);
  const fromCol = Math.min(MAX_COLUMN_INDEX, Math.max(0, normalized.end.col + 2));
  const supportsGrouping =
    options.type === 'col' || options.type === 'bar' || options.type === 'line' || options.type === 'area';
  return {
    id: nextChartId(),
    type: options.type,
    ...(supportsGrouping && options.grouping !== undefined && options.grouping !== 'clustered'
      ? { grouping: options.grouping }
      : {}),
    ...(options.showDataLabels === true ? { showDataLabels: true } : {}),
    ...(options.trendline === true ? { trendline: true } : {}),
    ...(options.title === undefined || options.title === '' ? {} : { title: options.title }),
    showLegend: options.showLegend ?? true,
    legendPosition: options.legendPosition ?? 'r',
    series,
    ...(options.view3D === undefined || options.view3D === false || !supportsView3D(options.type)
      ? {}
      : { view3D: options.view3D === true ? defaultView3D(options.type) : { ...options.view3D } }),
    ...(options.type === 'radar' && options.radarFilled === true ? { radarFilled: true } : {}),
    editable: true,
    anchor:
      options.anchor !== undefined
        ? cloneAnchor(options.anchor)
        : ({
            kind: 'oneCell',
            from: { col: fromCol, row: normalized.start.row, colOff: 0, rowOff: 0 },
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
