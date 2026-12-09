/**
 * Independent Python + openpyxl verification of Palier 3 OOXML features
 * (rich text shared strings, scripts customXml part, hidden solver_* defined names),
 * including the mandatory negative test case.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  createEmptyWorkbook,
  createScript,
  setCellRichText,
  setCellValue,
  setFormula,
  upsertScript,
} from '@cellforge/model';
import { saveSolverModelToWorkbook } from '@cellforge/engine';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_palier3.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/palier3.xlsx', import.meta.url));
const negativePath = fileURLToPath(new URL('../../../.cache/verify/palier3-negative.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl Palier 3 verification', () => {
  it('validates rich text runs, scripts customXml, and solver_* defined names in openpyxl', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Palier3' });
    const sheet = wb.sheets[0]!;
    setCellRichText(sheet, 'A1', [
      { text: 'Hot', bold: true, color: '#DC2626' },
      { text: ' deal', italic: true },
    ]);
    setCellValue(sheet, 'B1', 5);
    setFormula(sheet, 'C1', 'B1*2');

    saveSolverModelToWorkbook(wb, 'Palier3', {
      objective: 'C1',
      goal: 'max',
      variables: ['B1'],
      constraints: [{ cell: 'B1', op: '<=', rhs: 10 }],
      nonNegative: true,
      method: 'simplex',
      sheet: 'Palier3',
    });

    upsertScript(
      wb,
      createScript({
        name: 'AutoSum',
        code: 'cf.log("ok");',
      }),
    );

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(wb));
    const res = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(res.status, res.stdout + res.stderr).toBe(0);
  });

  it('fails when Palier 3 artifacts are absent (mandatory negative test)', async () => {
    const broken = createEmptyWorkbook({ firstSheetName: 'Palier3' });
    setCellValue(broken.sheets[0]!, 'A1', 'Hot deal');
    mkdirSync(dirname(negativePath), { recursive: true });
    writeFileSync(negativePath, await writeWorkbook(broken));
    const res = spawnSync(pythonPath, [verifierPath, negativePath], { encoding: 'utf8' });
    expect(res.status).toBe(1);
    expect(res.stdout).toContain('solver_opt present');
    expect(res.stdout).toContain('cellforge scripts customXml part');
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips Palier 3 verification without private venv', () => {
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
