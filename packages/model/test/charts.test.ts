/**
 * Chart helpers: series from a range and create/update/remove.
 */

import { describe, expect, it } from 'vitest';

import {
  EDITABLE_CHART_TYPES,
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  addChart,
  cloneChart,
  createChart,
  createEmptyWorkbook,
  defaultView3D,
  removeChart,
  seriesFromRange,
  setCell,
  setCellValue,
  supportsView3D,
  toCellKey,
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

  it('guards bottom-row ranges and ignores styled empty cells as headers', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    // Single row at MAX_ROW_INDEX with text header must not compute row MAX_ROW_INDEX + 1.
    setCellValue(sheet, toCellKey({ row: MAX_ROW_INDEX, col: 0 }), 'Cat');
    setCellValue(sheet, toCellKey({ row: MAX_ROW_INDEX, col: 1 }), 'Header');
    const bottomSeries = seriesFromRange(
      sheet,
      { start: { row: MAX_ROW_INDEX, col: 0 }, end: { row: MAX_ROW_INDEX, col: 1 } },
      'col',
    );
    expect(bottomSeries).toHaveLength(1);

    // Styled empty cell (t: 'z') on row 1 must not be mistaken for a header row.
    setCellValue(sheet, 'A1', 'Jan');
    setCell(sheet, 'B1', { t: 'z', s: 1 });
    setCellValue(sheet, 'A2', 'Feb');
    setCellValue(sheet, 'B2', 10);
    const noHeader = seriesFromRange(sheet, parseRange('A1:B2')!, 'col');
    expect(noHeader[0]!.values).toBe('Data!$B$1:$B$2');
    expect(noHeader[0]!.categories).toBe('Data!$A$1:$A$2');
  });
});

describe('createChart / update / remove', () => {
  it('inserts, updates, removes, clamps default anchor column, and clones caller anchor', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    setCellValue(sheet, 'A2', 2);
    const callerAnchor = {
      kind: 'oneCell' as const,
      from: { col: 3, row: 1, colOff: 0, rowOff: 0 },
      ext: { cx: 1000, cy: 1000 },
    };
    const chart = createChart(sheet, { type: 'line', title: 'L', dataRange: 'A1:A2', anchor: callerAnchor });
    callerAnchor.from.col = 99;
    expect(chart.anchor.from.col).toBe(3);

    addChart(sheet, chart);
    expect(sheet.charts).toHaveLength(1);

    const updated = { ...chart, title: 'L2' };
    expect(updateChart(sheet, updated)).toBe(true);
    expect(sheet.charts?.[0]?.title).toBe('L2');

    expect(removeChart(sheet, chart.id)).toBe(true);
    expect(sheet.charts).toBeUndefined();

    const rightEdge = createChart(sheet, {
      type: 'col',
      dataRange: { start: { row: 0, col: MAX_COLUMN_INDEX - 1 }, end: { row: 1, col: MAX_COLUMN_INDEX } },
    });
    expect(rightEdge.anchor.from.col).toBe(MAX_COLUMN_INDEX);
  });
});

describe('radar, bubble, surface and 3D', () => {
  function bubbleSheet() {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'X');
    setCellValue(sheet, 'B1', 'Y1');
    setCellValue(sheet, 'C1', 'Size1');
    setCellValue(sheet, 'D1', 'Y2');
    setCellValue(sheet, 'A2', 1);
    setCellValue(sheet, 'B2', 2);
    setCellValue(sheet, 'C2', 3);
    setCellValue(sheet, 'D2', 4);
    setCellValue(sheet, 'A3', 2);
    setCellValue(sheet, 'B3', 5);
    setCellValue(sheet, 'C3', 6);
    setCellValue(sheet, 'D3', 7);
    return sheet;
  }

  it('offers the new kinds for creation', () => {
    expect(EDITABLE_CHART_TYPES).toEqual(expect.arrayContaining(['radar', 'bubble', 'surface']));
  });

  it('reads bubbles as X, then (Y, size) pairs', () => {
    const sheet = bubbleSheet();
    const series = seriesFromRange(sheet, parseRange('A1:D3')!, 'bubble');
    expect(series).toHaveLength(2);
    expect(series[0]).toEqual({
      title: 'Y1',
      xValues: 'S!$A$2:$A$3',
      values: 'S!$B$2:$B$3',
      sizes: 'S!$C$2:$C$3',
    });
    // A trailing Y without a size column reuses itself as the size.
    expect(series[1]!.values).toBe('S!$D$2:$D$3');
    expect(series[1]!.sizes).toBe('S!$D$2:$D$3');
  });

  it('reads radar and surface like a category chart', () => {
    const sheet = bubbleSheet();
    for (const type of ['radar', 'surface'] as const) {
      const series = seriesFromRange(sheet, parseRange('A1:C3')!, type);
      expect(series.map((entry) => entry.title)).toEqual(['Y1', 'Size1']);
      expect(series[0]!.categories).toBe('S!$A$2:$A$3');
    }
  });

  it('knows which kinds have a 3D variant', () => {
    for (const type of ['col', 'bar', 'line', 'area', 'pie', 'surface'] as const) {
      expect(supportsView3D(type)).toBe(true);
    }
    for (const type of ['doughnut', 'scatter', 'radar', 'bubble'] as const) {
      expect(supportsView3D(type)).toBe(false);
    }
  });

  it('creates 3D charts only where a 3D variant exists', () => {
    const sheet = bubbleSheet();
    const three = createChart(sheet, { type: 'col', dataRange: 'A1:C3', view3D: true });
    expect(three.view3D).toEqual(defaultView3D('col'));
    expect(createChart(sheet, { type: 'scatter', dataRange: 'A1:C3', view3D: true }).view3D).toBeUndefined();
    expect(createChart(sheet, { type: 'col', dataRange: 'A1:C3', view3D: false }).view3D).toBeUndefined();
    const custom = createChart(sheet, { type: 'pie', dataRange: 'A1:B3', view3D: { rotX: 40 } });
    expect(custom.view3D).toEqual({ rotX: 40 });
  });

  it('flags a filled radar and clones the camera independently', () => {
    const sheet = bubbleSheet();
    const radar = createChart(sheet, { type: 'radar', dataRange: 'A1:C3', radarFilled: true });
    expect(radar.radarFilled).toBe(true);
    const chart = createChart(sheet, { type: 'surface', dataRange: 'A1:C3', view3D: true });
    const copy = cloneChart(chart);
    copy.view3D!.rotX = 80;
    expect(chart.view3D!.rotX).toBe(defaultView3D('surface').rotX);
  });
});
