/**
 * openpyxl reads conditional formatting and data validation rules CellForge wrote,
 * and rejects a workbook whose rules are missing (mandatory negative case).
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  addConditionalFormat,
  addDataValidation,
  createConditionalFormatRule,
  createDataValidation,
  createEmptyWorkbook,
  setCellValue,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_rules.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/rules.xlsx', import.meta.url));
const negativePath = fileURLToPath(new URL('../../../.cache/verify/rules-negative.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl rules verification', () => {
  it('reads conditional formatting (cellIs, dataBar, colorScale) and data validations', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Rules' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Choice');
    setCellValue(sheet, 'B1', 'Score');
    setCellValue(sheet, 'A2', 'Oui');
    setCellValue(sheet, 'B2', 80);

    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B10',
        kind: 'cellIs',
        operator: 'greaterThan',
        formula1: '50',
        style: { fillColor: 'D9EAD3', bold: true },
      }),
    );
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B10',
        kind: 'dataBar',
        dataBarColor: '638EC6',
      }),
    );
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B10',
        kind: 'colorScale',
        colorScaleColors: ['F8696B', 'FFEB84', '63BE7B'],
      }),
    );
    addDataValidation(
      sheet,
      createDataValidation({
        sqref: 'A2:A10',
        type: 'list',
        formula1: '"Oui,Non"',
        showDropDown: true,
      }),
    );
    addDataValidation(
      sheet,
      createDataValidation({
        sqref: 'B2:B10',
        type: 'whole',
        operator: 'between',
        formula1: '1',
        formula2: '100',
      }),
    );

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(workbook));
    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });

  it('fails on a workbook missing conditional formatting and validations (negative test)', async () => {
    const broken = createEmptyWorkbook({ firstSheetName: 'Rules' });
    setCellValue(broken.sheets[0]!, 'A1', 'Empty');
    mkdirSync(dirname(negativePath), { recursive: true });
    writeFileSync(negativePath, await writeWorkbook(broken));
    const result = spawnSync(pythonPath, [verifierPath, negativePath], { encoding: 'utf8' });
    expect(result.status).toBe(1);
    expect(result.stdout).toContain('cf rule count');
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips rules verification without the private venv', () => {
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
