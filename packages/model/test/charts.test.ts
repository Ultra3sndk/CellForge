/**
 * Chart helpers: series from a range and create/update/remove.
 */

import { describe, expect, it } from 'vitest';

import {
  addChart,
  createChart,
  createEmptyWorkbook,
  removeChart,
  seriesFromRange,
  setCellValue,
  updateChart,
} from '../src/index.js';
import { parseRange } from '../src/address.js';

describe('seriesFromRange', () => {
  it('uses the first row as titles and the first column as categories', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'S1');
    setCellValue(sheet, 'C1', 'S2');
    setCellValue(sheet, 'A2', 'A');
    setCellValue(sheet, 'B2', 1);
    setCellValue(sheet, 'C2', 2);
    setCellValue(sheet, 'A3', 'B');
    setCellValue(sheet, 'B3', 3);
    setCellValue(sheet, 'C3', 4);

    const series = seriesFromRange(sheet, parseRange('A1:C3')!, 'col');
    expect(series).toHaveLength(2);
    expect(series[0]!.title).toBe('S1');
    expect(series[0]!.categories).toContain('$A$2:$A$3');
    expect(series[0]!.values).toContain('$B$2:$B$3');
    expect(series[1]!.title).toBe('S2');
  });

  it('builds scatter series from X/Y columns', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'X');
    setCellValue(sheet, 'B1', 'Y');
    setCellValue(sheet, 'A2', 1);
    setCellValue(sheet, 'B2', 2);
    setCellValue(sheet, 'A3', 3);
    setCellValue(sheet, 'B3', 6);

    const series = seriesFromRange(sheet, parseRange('A1:B3')!, 'scatter');
    expect(series).toHaveLength(1);
    expect(series[0]!.title).toBe('Y');
    expect(series[0]!.xValues).toContain('$A$2:$A$3');
    expect(series[0]!.values).toContain('$B$2:$B$3');
  });
});

describe('createChart / update / remove', () => {
  it('inserts, updates, and removes a chart on a sheet', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    setCellValue(sheet, 'A2', 2);
    const chart = createChart(sheet, { type: 'line', title: 'L', dataRange: 'A1:A2' });
    addChart(sheet, chart);
    expect(sheet.charts).toHaveLength(1);

    const updated = { ...chart, title: 'L2' };
    expect(updateChart(sheet, updated)).toBe(true);
    expect(sheet.charts?.[0]?.title).toBe('L2');

    expect(removeChart(sheet, chart.id)).toBe(true);
    expect(sheet.charts).toBeUndefined();
  });
});
