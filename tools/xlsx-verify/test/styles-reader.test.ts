/**
 * openpyxl reads the gradient fills, theme colours, underlines and baseline shifts
 * CellForge wrote.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  createEmptyWorkbook,
  gradientFill,
  internStyle,
  setCellValue,
  themeFill,
  withFontThemeColor,
  type CellStyleModel,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_styles.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/styles.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl style verification', () => {
  it('reads a gradient, theme colours, a double underline and a baseline shift', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
    const sheet = workbook.sheets[0]!;
    const styles: CellStyleModel[] = [
      {
        fill: gradientFill(workbook, {
          degree: 90,
          stops: [
            { position: 0, color: 'FFFF0000' },
            { position: 1, theme: { theme: 4 } },
          ],
        }),
      },
      { font: withFontThemeColor(workbook, { bold: true }, { theme: 4, tint: 0.4 }) },
      { fill: themeFill(workbook, { theme: 5, tint: -0.25 }) },
      { border: { top: { style: 'thin', color: 'FFFFC000', colorTheme: { theme: 7 } } } },
      { font: { underline: true, underlineStyle: 'double' } },
      { font: { underline: true, underlineStyle: 'doubleAccounting' } },
      { font: { vertAlign: 'superscript' } },
      { font: { vertAlign: 'subscript' } },
    ];
    styles.forEach((style, index) => {
      const ref = `A${index + 1}`;
      setCellValue(sheet, ref, `style ${index + 1}`);
      sheet.cells.get(ref)!.s = internStyle(workbook.styles, style);
    });

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(workbook));
    const result = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips style verification without the private venv', () => {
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
