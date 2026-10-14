/**
 * openpyxl reads tables CellForge wrote.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { createEmptyWorkbook, insertTable, setCellValue } from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_tables.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/tables.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl table verification', () => {
  it('reads two tables, one with a totals row and a style flag', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Sales');
    for (const [index, region] of ['East', 'West', 'North'].entries()) {
      setCellValue(sheet, `A${index + 2}`, region);
      setCellValue(sheet, `B${index + 2}`, (index + 1) * 10);
    }
    insertTable(workbook, sheet, { range: 'A1:B4', name: 'Ventes' });

    setCellValue(sheet, 'D1', 'Item');
    setCellValue(sheet, 'E1', 'Qty');
    for (const [index, item] of ['x', 'y', 'z'].entries()) {
      setCellValue(sheet, `D${index + 2}`, item);
      setCellValue(sheet, `E${index + 2}`, index + 1);
    }
    insertTable(workbook, sheet, { range: 'D1:E5', name: 'Totaux', totalsRow: true, showLastColumn: true });

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(workbook));
    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips table verification without the private venv', () => {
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
