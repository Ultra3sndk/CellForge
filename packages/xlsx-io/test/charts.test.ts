/**
 * DrawingML charts: create, round-trip, and re-read.
 */

import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import {
  createChart,
  createEmptyWorkbook,
  setCellValue,
  type ChartType,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';

const TYPES: readonly ChartType[] = ['col', 'bar', 'line', 'pie', 'doughnut', 'area', 'scatter'];

function sampleWorkbook(type: ChartType) {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Cat');
  setCellValue(sheet, 'B1', 'S1');
  setCellValue(sheet, 'C1', 'S2');
  setCellValue(sheet, 'A2', 'A');
  setCellValue(sheet, 'B2', 10);
  setCellValue(sheet, 'C2', 15);
  setCellValue(sheet, 'A3', 'B');
  setCellValue(sheet, 'B3', 20);
  setCellValue(sheet, 'C3', 25);
  setCellValue(sheet, 'A4', 'C');
  setCellValue(sheet, 'B4', 30);
  setCellValue(sheet, 'C4', 35);
  if (type === 'scatter') {
    setCellValue(sheet, 'A10', 'X');
    setCellValue(sheet, 'B10', 'Y');
    setCellValue(sheet, 'A11', 1);
    setCellValue(sheet, 'B11', 2);
    setCellValue(sheet, 'A12', 3);
    setCellValue(sheet, 'B12', 6);
  }
  const range = type === 'scatter' ? 'A10:B12' : 'A1:C4';
  const chart = createChart(sheet, { type, title: `Title ${type}`, dataRange: range, showLegend: true });
  sheet.charts = [chart];
  return workbook;
}

describe('chart model write/read', () => {
  for (const type of TYPES) {
    it(`round-trips a ${type} chart`, async () => {
      const workbook = sampleWorkbook(type);
      const bytes = await writeWorkbook(workbook);
      const { model } = await readWorkbook(bytes);
      const chart = model.sheets[0]?.charts?.[0];
      expect(chart).toBeDefined();
      expect(chart!.editable).toBe(true);
      expect(chart!.type).toBe(type);
      expect(chart!.title).toBe(`Title ${type}`);
      expect(chart!.showLegend).toBe(true);
      expect(chart!.series.length).toBeGreaterThan(0);
      expect(chart!.series[0]!.values.length).toBeGreaterThan(0);
    });
  }

  it('keeps an unsupported chart part byte-for-byte', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const raw =
      `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
      `<c:chart><c:plotArea><c:radarChart><c:ser><c:idx val="0"/><c:order val="0"/>` +
      `<c:val><c:numRef><c:f>S!$B$1:$B$3</c:f></c:numRef></c:val></c:ser>` +
      `<c:axId val="10"/></c:radarChart></c:plotArea></c:chart></c:chartSpace>`;
    workbook.sheets[0]!.charts = [
      {
        id: 'chart-radar',
        showLegend: false,
        series: [{ values: 'S!$B$1:$B$3' }],
        editable: false,
        rawXml: raw,
        anchor: {
          kind: 'oneCell',
          from: { col: 4, row: 1, colOff: 0, rowOff: 0 },
          ext: { cx: 5_400_000, cy: 2_700_000 },
        },
      },
    ];
    const bytes = await writeWorkbook(workbook);
    const { model } = await readWorkbook(bytes);
    const chart = model.sheets[0]?.charts?.[0];
    expect(chart?.editable).toBe(false);
    expect(chart?.rawXml).toContain('radarChart');
    expect(chart?.rawXml).toContain('S!$B$1:$B$3');
  });
});

describe('openpyxl-authored charts', () => {
  const samplePath = fileURLToPath(new URL('../../../.cache/chart-sample.xlsx', import.meta.url));

  it('reads every chart type from the openpyxl fixture', async () => {
    let bytes: Uint8Array;
    try {
      bytes = new Uint8Array(readFileSync(samplePath));
    } catch {
      // The fixture is produced by a local script; skip when absent.
      return;
    }
    const { model, report } = await readWorkbook(bytes);
    const charts = model.sheets[0]?.charts ?? [];
    expect(charts.length).toBe(7);
    expect(charts.map((chart) => chart.type).sort()).toEqual(
      ['area', 'bar', 'col', 'doughnut', 'line', 'pie', 'scatter'].sort(),
    );
    expect(charts.every((chart) => chart.editable)).toBe(true);
    expect(report.preserved.some((entry) => entry.feature === 'charts')).toBe(true);

    const written = await writeWorkbook(model);
    const again = await readWorkbook(written);
    expect(again.model.sheets[0]?.charts?.length).toBe(7);
    expect(again.model.sheets[0]?.charts?.map((chart) => chart.type)).toEqual(
      charts.map((chart) => chart.type),
    );
  });
});
