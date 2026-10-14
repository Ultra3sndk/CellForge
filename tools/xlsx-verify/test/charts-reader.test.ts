/**
 * openpyxl reads charts CellForge wrote.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  createChart,
  createEmptyWorkbook,
  setCellValue,
  type ChartType,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_charts.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/charts.xlsx', import.meta.url));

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
const THREE_D: readonly ChartType[] = ['col', 'line', 'area', 'pie', 'surface'];

describe.runIf(exists(pythonPath))('openpyxl chart verification', () => {
  it('reads every chart kind CellForge wrote', async () => {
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
    setCellValue(sheet, 'C10', 'Size');
    setCellValue(sheet, 'C11', 4);
    setCellValue(sheet, 'C12', 8);

    const rangeOf = (type: ChartType): string =>
      type === 'scatter' ? 'A10:B12' : type === 'bubble' ? 'A10:C12' : 'A1:B3';
    sheet.charts = [
      ...TYPES.map((type) => createChart(sheet, { type, title: `Title ${type}`, dataRange: rangeOf(type) })),
      ...THREE_D.map((type) =>
        createChart(sheet, {
          type,
          title: `Title 3D ${type}`,
          dataRange: rangeOf(type),
          view3D: type === 'col' ? { rotX: 20, rotY: 30, rightAngleAxes: true } : true,
        }),
      ),
    ];

    const bytes = await writeWorkbook(workbook);
    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, bytes);

    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips chart verification without the private venv', () => {
    expect(exists(pythonPath)).toBe(false);
  });
});

function exists(path: string): boolean {
  try {
    return spawnSync(path, ['-c', 'import openpyxl'], { encoding: 'utf8' }).status === 0;
  } catch {
    return false;
  }
}
