/**
 * Independent Python + openpyxl verification of CellForge sparklines and combo charts,
 * including a mandatory negative test case proving broken workbooks fail.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  addChart,
  addSparkline,
  createChart,
  createEmptyWorkbook,
  createSparkline,
  setCellValue,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_sparklines.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/palier2.xlsx', import.meta.url));
const negativePath = fileURLToPath(new URL('../../../.cache/verify/palier2-negative.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl Palier 2 verification', () => {
  it('validates sparklines and combo charts in openpyxl', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Dash' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Q');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'C1', 'Margin');
    setCellValue(sheet, 'A2', 'Q1');
    setCellValue(sheet, 'B2', 100);
    setCellValue(sheet, 'C2', 20);
    setCellValue(sheet, 'A3', 'Q2');
    setCellValue(sheet, 'B3', 150);
    setCellValue(sheet, 'C3', 30);

    addSparkline(sheet, createSparkline({ cell: 'D2', dataRange: 'B2:C2', type: 'line' }));
    addSparkline(sheet, createSparkline({ cell: 'D3', dataRange: 'B3:C3', type: 'column' }));

    const combo = createChart(sheet, { type: 'col', title: 'Sales vs Margin', dataRange: 'A1:C3' });
    combo.comboSecondaryType = 'line';
    combo.series[1]!.secondaryAxis = true;
    addChart(sheet, combo);

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(wb));
    const res = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(res.status, res.stdout + res.stderr).toBe(0);
  });

  it('fails when sparklines and combo chart are missing (negative test)', async () => {
    const broken = createEmptyWorkbook({ firstSheetName: 'Dash' });
    setCellValue(broken.sheets[0]!, 'A1', 1);
    mkdirSync(dirname(negativePath), { recursive: true });
    writeFileSync(negativePath, await writeWorkbook(broken));
    const res = spawnSync(pythonPath, [verifierPath, negativePath], { encoding: 'utf8' });
    expect(res.status).toBe(1);
    expect(res.stdout).toContain('sparklineGroup count');
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips Palier 2 verification without private venv', () => {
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
