/**
 * openpyxl and a plain package reader read pictures and shapes CellForge wrote.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  addDrawing,
  addSheet,
  createChart,
  createEmptyWorkbook,
  createImage,
  createShape,
  setCellValue,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_drawings.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/drawings.xlsx', import.meta.url));

/** A valid 1 × 1 PNG. */
const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (character) => character.charCodeAt(0),
);

describe.runIf(exists(pythonPath))('openpyxl drawing verification', () => {
  it('reads pictures and shapes on two sheets, beside a chart', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'A2', 'East');
    setCellValue(sheet, 'B2', 10);
    sheet.charts = [createChart(sheet, { type: 'col', dataRange: 'A1:B2' })];
    addDrawing(sheet, createImage(sheet, { data: PNG_1X1, at: 'D2', description: 'Logo' }));
    addDrawing(sheet, createImage(sheet, { data: PNG_1X1, at: 'A10' }));
    addDrawing(sheet, createShape(sheet, { preset: 'roundRect', at: 'F2', fill: '4472C4', line: '2F528F', text: 'Ligne 1\n\nLigne 3 & <fin>' }));

    const other = addSheet(workbook, 'Autre');
    setCellValue(other, 'A1', 1);
    addDrawing(other, createImage(other, { data: PNG_1X1, at: 'B2' }));
    addDrawing(other, createShape(other, { preset: 'star5', at: 'D4' }));

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(workbook));
    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips drawing verification without the private venv', () => {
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
