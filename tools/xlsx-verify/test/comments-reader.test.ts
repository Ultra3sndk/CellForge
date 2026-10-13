/**
 * openpyxl reads notes CellForge wrote.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { addSheet, createEmptyWorkbook, insertTable, setCellValue, setComment } from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_comments.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/comments.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl comment verification', () => {
  it('reads notes on two sheets, beside a table', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'B2', 10);
    insertTable(workbook, sheet, { range: 'A1:B2', name: 'Ventes' });
    setComment(sheet, 'B2', 'Vérifier ce chiffre', { author: 'Claire' });
    setComment(sheet, 'D4', 'ligne 1\nligne 2 & <fin>', { author: 'Ben', visible: true, width: 200, height: 80 });

    const other = addSheet(workbook, 'Autre');
    setCellValue(other, 'A1', 1);
    setComment(other, 'C3', "sur l'autre feuille");

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(workbook));
    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips comment verification without the private venv', () => {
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
