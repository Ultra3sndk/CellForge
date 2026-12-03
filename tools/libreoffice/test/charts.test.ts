/**
 * LibreOffice headless re-save of a workbook that holds DrawingML charts.
 *
 * Skips when soffice is absent. When present, asks LibreOffice to convert the
 * file and checks that our reader still finds the seven chart kinds afterwards.
 */

import { describe, expect, it } from 'vitest';

import {
  createChart,
  createEmptyWorkbook,
  setCellValue,
  type ChartType,
} from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { findSoffice } from '../find-soffice.js';
import { recalcWithLibreOffice } from '../recalc.js';

const soffice = findSoffice();
const TYPES: readonly ChartType[] = ['col', 'bar', 'line', 'pie', 'doughnut', 'area', 'scatter'];

describe.runIf(soffice !== undefined)('LibreOffice chart round-trip', () => {
  it('keeps every chart kind after a headless re-save', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'S1');
    setCellValue(sheet, 'A2', 'A');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'A3', 'B');
    setCellValue(sheet, 'B3', 20);
    setCellValue(sheet, 'A10', 'X');
    setCellValue(sheet, 'B10', 'Y');
    setCellValue(sheet, 'A11', 1);
    setCellValue(sheet, 'B11', 2);
    setCellValue(sheet, 'A12', 3);
    setCellValue(sheet, 'B12', 6);
    sheet.charts = TYPES.map((type) =>
      createChart(sheet, {
        type,
        title: `Title ${type}`,
        dataRange: type === 'scatter' ? 'A10:B12' : 'A1:B3',
      }),
    );

    const written = await writeWorkbook(workbook);
    const { bytes } = recalcWithLibreOffice(written);
    const { model } = await readWorkbook(bytes);
    const charts = model.sheets[0]?.charts ?? [];
    expect(charts.map((chart) => chart.type).sort()).toEqual([...TYPES].sort());
    const nonEditable = charts.filter((chart) => !chart.editable).map((chart) => ({
      type: chart.type,
      rawXml: chart.rawXml,
    }));
    expect(nonEditable).toEqual([]);
  });
});

describe.runIf(soffice !== undefined)('LibreOffice radar, bubble, surface and 3D charts', () => {
  it('still opens and re-saves them as charts', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'S1');
    setCellValue(sheet, 'C1', 'S2');
    for (let row = 2; row <= 5; row += 1) {
      setCellValue(sheet, `A${row}`, `R${row}`);
      setCellValue(sheet, `B${row}`, row * 3);
      setCellValue(sheet, `C${row}`, row * 2);
    }
    sheet.charts = [
      createChart(sheet, { type: 'radar', title: 'radar', dataRange: 'A1:C5' }),
      createChart(sheet, { type: 'bubble', title: 'bubble', dataRange: 'B1:C5' }),
      createChart(sheet, { type: 'surface', title: 'surface', dataRange: 'A1:C5' }),
      createChart(sheet, { type: 'col', title: 'col3d', dataRange: 'A1:C5', view3D: true }),
      createChart(sheet, { type: 'pie', title: 'pie3d', dataRange: 'A1:B5', view3D: true }),
    ];
    const { bytes } = recalcWithLibreOffice(await writeWorkbook(workbook));
    const { model } = await readWorkbook(bytes);
    // LibreOffice may rewrite a kind it models differently; the charts must survive.
    expect(model.sheets[0]?.charts?.length).toBe(5);
  });
});

describe.runIf(soffice === undefined)('LibreOffice absent', () => {
  it('skips the chart harness', () => {
    expect(soffice).toBeUndefined();
  });
});
