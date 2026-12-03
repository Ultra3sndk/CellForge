/**
 * Chart overlay helpers: live series resolution and anchor ↔ pixel boxes.
 */

import {
  addSheet,
  createChart,
  createEmptyWorkbook,
  setCellValue,
  type ChartModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { chartDataRangeA1, parseChartRange, resolveChartData } from '../src/chart-data.js';
import {
  COLUMN_HEADER_HEIGHT,
  ROW_HEADER_WIDTH,
  anchorFromBox,
  chartBox,
  emuToPixels,
  pixelsToEmu,
} from '../src/chart-layout.js';

describe('resolveChartData', () => {
  it('reads current cell values for categories and series', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'A2', 'Jan');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'A3', 'Feb');
    setCellValue(sheet, 'B3', 20);
    const chart = createChart(sheet, { type: 'col', dataRange: 'A1:B3', title: 'T' });

    const resolved = resolveChartData(workbook, sheet, chart);
    expect(resolved).toHaveLength(1);
    expect(resolved[0]!.title).toBe('Sales');
    expect(resolved[0]!.categories).toEqual(['Jan', 'Feb']);
    expect(resolved[0]!.values).toEqual([10, 20]);

    setCellValue(sheet, 'B2', 99);
    expect(resolveChartData(workbook, sheet, chart)[0]!.values).toEqual([99, 20]);
  });

  it('resolves scatter X/Y columns as numbers', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'X');
    setCellValue(sheet, 'B1', 'Y');
    setCellValue(sheet, 'A2', 1);
    setCellValue(sheet, 'B2', 2);
    setCellValue(sheet, 'A3', 3);
    setCellValue(sheet, 'B3', 6);
    const chart = createChart(sheet, { type: 'scatter', dataRange: 'A1:B3' });

    const resolved = resolveChartData(workbook, sheet, chart);
    expect(resolved[0]!.xValues).toEqual([1, 3]);
    expect(resolved[0]!.values).toEqual([2, 6]);
  });

  it('treats literal titles like Q1, H1 and FY2026 as literals rather than cell references', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'Q1', 'WRONG');
    setCellValue(sheet, 'H1', 'WRONG');
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 20);
    const chart: ChartModel = {
      id: 'c-lit',
      type: 'col',
      showLegend: true,
      editable: true,
      anchor: { kind: 'oneCell', from: { col: 0, row: 0, colOff: 0, rowOff: 0 } },
      series: [
        { title: 'Q1', values: 'Data!$A$1:$A$2' },
        { title: 'H1', values: 'Data!$A$1:$A$2' },
        { title: 'FY2026', values: 'Data!$A$1:$A$2' },
        { title: 'Q1: Ventes', values: 'Data!$A$1:$A$2' },
        { title: 'Data!$Q$1', values: 'Data!$A$1:$A$2' },
      ],
    };

    const resolved = resolveChartData(workbook, sheet, chart);
    expect(resolved.map((entry) => entry.title)).toEqual(['Q1', 'H1', 'FY2026', 'Q1: Ventes', 'WRONG']);
  });

  it('does not fall back to the active sheet when an explicit sheet name is missing', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Active' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 999);
    const chart: ChartModel = {
      id: 'c-missing',
      type: 'line',
      showLegend: false,
      editable: true,
      anchor: { kind: 'oneCell', from: { col: 0, row: 0, colOff: 0, rowOff: 0 } },
      series: [{ values: 'DeletedSheet!$A$1:$A$1' }],
    };

    expect(resolveChartData(workbook, sheet, chart)[0]!.values).toEqual([]);
  });

  it('parses sheet-qualified ranges and reconstructs the complete chart data range for editing', () => {
    expect(parseChartRange('Feuille1!$A$1:$C$5')).toEqual({
      sheetName: 'Feuille1',
      range: { start: { row: 0, col: 0 }, end: { row: 4, col: 2 } },
    });
    expect(parseChartRange("='Ma ''Feuille'''!B2:D4")).toEqual({
      sheetName: "Ma 'Feuille'",
      range: { start: { row: 1, col: 1 }, end: { row: 3, col: 3 } },
    });
    expect(parseChartRange('A1:C3')).toEqual({
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
    });
    expect(parseChartRange('invalid')).toBeUndefined();

    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'S1');
    setCellValue(sheet, 'C1', 'S2');
    setCellValue(sheet, 'A2', 'Jan');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'C2', 20);
    setCellValue(sheet, 'A3', 'Feb');
    setCellValue(sheet, 'B3', 30);
    setCellValue(sheet, 'C3', 40);

    const chart = createChart(sheet, { type: 'col', dataRange: 'A1:C3' });
    expect(chartDataRangeA1(workbook, sheet, chart)).toBe('A1:C3');

    const other = addSheet(workbook, 'Summary');
    expect(chartDataRangeA1(workbook, other, chart)).toBe('Data!A1:C3');
  });
});

describe('chartBox / anchorFromBox', () => {
  it('places a one-cell chart after the row/column headers', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    const chart: ChartModel = {
      id: 'c1',
      type: 'line',
      showLegend: true,
      series: [{ values: 'S!$A$1:$A$2' }],
      editable: true,
      anchor: {
        kind: 'oneCell',
        from: { col: 0, row: 0, colOff: 0, rowOff: 0 },
        ext: { cx: pixelsToEmu(200), cy: pixelsToEmu(100) },
      },
    };

    const box = chartBox(sheet, chart);
    expect(box.left).toBe(ROW_HEADER_WIDTH);
    expect(box.top).toBe(COLUMN_HEADER_HEIGHT);
    expect(box.width).toBeCloseTo(200, 0);
    expect(box.height).toBeCloseTo(100, 0);
  });

  it('round-trips a pixel box through a one-cell anchor', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    const box = { left: ROW_HEADER_WIDTH + 40, top: COLUMN_HEADER_HEIGHT + 30, width: 180, height: 90 };
    const anchor = anchorFromBox(sheet, box);
    expect(anchor.kind).toBe('oneCell');
    expect(anchor.ext?.cx).toBe(pixelsToEmu(180));
    expect(anchor.ext?.cy).toBe(pixelsToEmu(90));

    const again = chartBox(sheet, {
      id: 'c2',
      type: 'bar',
      showLegend: false,
      series: [{ values: 'S!$A$1' }],
      editable: true,
      anchor,
    });
    expect(again.left).toBeCloseTo(box.left, 0);
    expect(again.top).toBeCloseTo(box.top, 0);
    expect(again.width).toBeCloseTo(box.width, 0);
    expect(again.height).toBeCloseTo(box.height, 0);
  });

  it('converts EMU and pixels consistently', () => {
    expect(emuToPixels(pixelsToEmu(96))).toBeCloseTo(96, 5);
  });
});
