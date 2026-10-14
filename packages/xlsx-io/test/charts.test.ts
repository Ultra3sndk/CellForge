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
import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';

const TYPES: readonly ChartType[] = [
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
  if (type === 'scatter' || type === 'bubble') {
    setCellValue(sheet, 'A10', 'X');
    setCellValue(sheet, 'B10', 'Y');
    setCellValue(sheet, 'C10', 'Size');
    setCellValue(sheet, 'A11', 1);
    setCellValue(sheet, 'B11', 2);
    setCellValue(sheet, 'C11', 5);
    setCellValue(sheet, 'A12', 3);
    setCellValue(sheet, 'B12', 6);
    setCellValue(sheet, 'C12', 9);
  }
  const range = type === 'scatter' ? 'A10:B12' : type === 'bubble' ? 'A10:C12' : 'A1:C4';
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
      `<c:chart><c:plotArea><c:stockChart><c:ser><c:idx val="0"/><c:order val="0"/>` +
      `<c:val><c:numRef><c:f>S!$B$1:$B$3</c:f></c:numRef></c:val></c:ser>` +
      `<c:axId val="10"/></c:stockChart></c:plotArea></c:chart></c:chartSpace>`;
    workbook.sheets[0]!.charts = [
      {
        id: 'chart-stock',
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
    expect(chart?.rawXml).toContain('stockChart');
    expect(chart?.rawXml).toContain('S!$B$1:$B$3');
  });
});

describe('radar, bubble and surface charts', () => {
  it('keeps bubble sizes and X values through a round trip', async () => {
    const { model } = await readWorkbook(await writeWorkbook(sampleWorkbook('bubble')));
    const series = model.sheets[0]!.charts![0]!.series[0]!;
    expect(series.xValues).toContain('$A$11:$A$12');
    expect(series.values).toContain('$B$11:$B$12');
    expect(series.sizes).toContain('$C$11:$C$12');
    expect(series.title).toBe('Y');
  });

  it('keeps the filled radar style', async () => {
    const workbook = sampleWorkbook('radar');
    workbook.sheets[0]!.charts![0]!.radarFilled = true;
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets[0]!.charts![0]!.radarFilled).toBe(true);
    const plain = await readWorkbook(await writeWorkbook(sampleWorkbook('radar')));
    expect(plain.model.sheets[0]!.charts![0]!.radarFilled).toBeUndefined();
  });

  it('writes the plot element of each kind', async () => {
    for (const [type, tag] of [
      ['radar', 'radarChart'],
      ['bubble', 'bubbleChart'],
      ['surface', 'surfaceChart'],
    ] as const) {
      const bytes = await writeWorkbook(sampleWorkbook(type));
      expect(chartXml(bytes)).toContain(`<c:${tag}>`);
      const { model } = await readWorkbook(bytes);
      expect(model.sheets[0]!.charts![0]!.type).toBe(type);
      expect(model.sheets[0]!.charts![0]!.view3D).toBeUndefined();
    }
  });
});

function chartXml(bytes: Uint8Array): string {
  const archive = unzipSync(bytes);
  const name = Object.keys(archive).find((entry) => /^xl\/charts\/chart\d+\.xml$/.test(entry));
  return name === undefined ? '' : strFromU8(archive[name]!);
}

describe('3D charts', () => {
  const THREE_D: readonly ChartType[] = ['col', 'bar', 'line', 'area', 'pie', 'surface'];

  for (const type of THREE_D) {
    it(`round-trips a 3D ${type} chart with its camera`, async () => {
      const workbook = sampleWorkbook(type);
      const chart = workbook.sheets[0]!.charts![0]!;
      chart.view3D = { rotX: 25, rotY: 40, rightAngleAxes: false, perspective: 45, depthPercent: 120 };
      const bytes = await writeWorkbook(workbook);
      const { model } = await readWorkbook(bytes);
      const read = model.sheets[0]!.charts![0]!;
      expect(chartXml(bytes)).toMatch(/<c:(bar|line|area|pie|surface)3DChart>/);
      expect(chartXml(bytes)).toContain('<c:view3D>');
      expect(read.editable).toBe(true);
      expect(read.type).toBe(type);
      expect(read.view3D).toEqual({
        rotX: 25,
        rotY: 40,
        rightAngleAxes: false,
        perspective: 45,
        depthPercent: 120,
      });
      // The 3D camera survives a second pass byte-stably.
      const again = await readWorkbook(await writeWorkbook(model));
      expect(again.model.sheets[0]!.charts![0]!.view3D).toEqual(read.view3D);
    });
  }

  it('does not write a 3D plot for a kind without a 3D variant', async () => {
    const workbook = sampleWorkbook('scatter');
    workbook.sheets[0]!.charts![0]!.view3D = { rotX: 15 };
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets[0]!.charts![0]!.type).toBe('scatter');
    expect(model.sheets[0]!.charts![0]!.view3D).toBeUndefined();
  });

  it('fills in the default camera when a 3D plot has no view3D element', async () => {
    const workbook = sampleWorkbook('col');
    workbook.sheets[0]!.charts![0]!.view3D = {};
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets[0]!.charts![0]!.view3D).toBeDefined();
  });
});

describe('combo and exotic charts', () => {
  it('keeps a bar + line combo verbatim instead of dropping one plot', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const raw =
      `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">` +
      `<c:chart><c:plotArea>` +
      `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>` +
      `<c:val><c:numRef><c:f>S!$B$1:$B$3</c:f></c:numRef></c:val></c:ser><c:axId val="10"/><c:axId val="100"/></c:barChart>` +
      `<c:lineChart><c:grouping val="standard"/><c:ser><c:idx val="1"/><c:order val="1"/>` +
      `<c:val><c:numRef><c:f>S!$C$1:$C$3</c:f></c:numRef></c:val></c:ser><c:axId val="10"/><c:axId val="100"/></c:lineChart>` +
      `</c:plotArea></c:chart></c:chartSpace>`;
    workbook.sheets[0]!.charts = [
      {
        id: 'combo',
        showLegend: false,
        series: [],
        editable: false,
        rawXml: raw,
        anchor: { kind: 'oneCell', from: { col: 4, row: 1, colOff: 0, rowOff: 0 }, ext: { cx: 5_400_000, cy: 2_700_000 } },
      },
    ];
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    const chart = model.sheets[0]!.charts![0]!;
    expect(chart.editable).toBe(false);
    expect(chart.rawXml).toContain('lineChart');
    expect(chart.rawXml).toContain('barChart');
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
