/**
 * openpyxl reads the dynamic arrays the engine computed and CellForge wrote.
 *
 * The loop is the one a user takes: type the formulas, let the engine spill them,
 * save, and open the file somewhere else. A second test reads the file back and
 * has the engine calculate it again, which must change nothing.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { applyCalculation, calculateWorkbook } from '@cellforge/engine';
import { createEmptyWorkbook, setCellValue, setFormula, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_dynamic_arrays.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/dynamic-arrays.xlsx', import.meta.url));

function build(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Spill' });
  const sheet = workbook.sheets[0]!;
  const fruit: [string, number][] = [
    ['apple', 3],
    ['pear', 1],
    ['apple', 3],
    ['fig', 8],
    ['pear', 2],
    ['kiwi', 5],
  ];
  fruit.forEach(([name, quantity], index) => {
    setCellValue(sheet, `A${index + 1}`, name);
    setCellValue(sheet, `B${index + 1}`, quantity);
  });
  setFormula(sheet, 'H1', 'SORT(B1:B6)');
  setFormula(sheet, 'J1', 'UNIQUE(A1:A6)');
  setFormula(sheet, 'L1', 'FILTER(A1:B6,B1:B6>2)');
  setFormula(sheet, 'O1', 'SEQUENCE(2,3)');
  setFormula(sheet, 'S1', 'XLOOKUP("fig",A1:A6,B1:B6)');
  setFormula(sheet, 'T1', 'LET(x,2,x*3)');
  setFormula(sheet, 'U1', 'SUM(B1:B6)');
  // The single-cell result of a function that can spill is still a dynamic formula.
  sheet.cells.get('S1')!.D = true;
  sheet.cells.get('S1')!.F = 'S1';
  return workbook;
}

describe.runIf(exists(pythonPath))('openpyxl dynamic array verification', () => {
  it('reads spill ranges, prefixed names and spilled values', async () => {
    const workbook = build();
    applyCalculation(workbook, calculateWorkbook(workbook));

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(workbook));
    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips dynamic array verification without the private venv', () => {
    expect(exists(pythonPath)).toBe(false);
  });
});

describe('the engine over a file it did not just compute', () => {
  it('finds the same values after a write and a read, and changes nothing', async () => {
    const workbook = build();
    applyCalculation(workbook, calculateWorkbook(workbook));
    const { model } = await readWorkbook(await writeWorkbook(workbook));

    const recomputed = calculateWorkbook(model);
    const sheet = model.sheets[0]!;
    expect(recomputed.cells.get(sheet.id)?.get('H1')).toMatchObject({ spill: 'H1:H6', value: 1 });
    expect(recomputed.cells.get(sheet.id)?.get('M4')).toMatchObject({ value: 5, spilledFrom: 'L1' });

    const before = JSON.stringify([...sheet.cells]);
    applyCalculation(model, recomputed);
    expect(JSON.stringify([...sheet.cells])).toBe(before);
  });
});

function exists(path: string): boolean {
  try {
    return spawnSync(path, ['-c', 'import openpyxl'], { encoding: 'utf8' }).status === 0;
  } catch {
    return false;
  }
}
