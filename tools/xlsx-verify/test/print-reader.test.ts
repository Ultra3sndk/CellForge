/**
 * openpyxl and the platform's PDF renderer on page setup: what CellForge writes
 * for a sheet that prints is what an independent reader finds; the settings of a
 * file another tool wrote survive a round trip; and the PDF export opens.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { addSheet, createEmptyWorkbook, parseRange, setCellValue, setPageSetup, setPrintArea, setPrintTitles } from '@cellforge/model';
import { readWorkbook, workbookToPdf, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_print.py', import.meta.url));
const folder = fileURLToPath(new URL('../../../.cache/verify/', import.meta.url));

/** Runs the verifier and fails the test with its output when it does not exit 0. */
function run(...args: string[]): void {
  const result = spawnSync(pythonPath, [verifierPath, ...args], { encoding: 'utf8' });
  expect(result.status, result.stdout + result.stderr).toBe(0);
}

describe.runIf(exists(pythonPath))('openpyxl page setup verification', () => {
  it('reads what the writer produced from the model', async () => {
    const model = createEmptyWorkbook({ firstSheetName: 'Ventes' });
    const sheet = model.sheets[0]!;
    for (let row = 1; row <= 5; row += 1) setCellValue(sheet, `A${row}`, `ligne ${row}`);
    sheet.tabColor = 'FF0000';
    setPageSetup(sheet, {
      orientation: 'landscape',
      paperSize: 9,
      scale: 80,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      firstPageNumber: 2,
      margins: { left: 1, right: 1, top: 1.25, bottom: 1.25, header: 0.5, footer: 0.5 },
      centerHorizontally: true,
      printGridlines: true,
      printHeadings: true,
      headerFooter: {
        oddHeader: '&CRapport <titre>',
        oddFooter: '&LPage &P sur &N&R&F',
        differentFirst: true,
        firstHeader: '&CCouverture',
      },
      rowBreaks: [20, 40],
      colBreaks: [4],
    });
    setPrintArea(model, sheet, [parseRange('A1:C5')!]);
    setPrintTitles(model, sheet, { rows: { start: 0, end: 1 }, columns: { start: 0, end: 0 } });
    addSheet(model, 'Vide');

    mkdirSync(folder, { recursive: true });
    const path = `${folder}print-written.xlsx`;
    writeFileSync(path, await writeWorkbook(model));
    run('check', path);
  });

  it('keeps the setup of a file another tool wrote', async () => {
    mkdirSync(folder, { recursive: true });
    const source = `${folder}print-foreign.xlsx`;
    run('make', source);
    run('foreign', source);

    const { model } = await readWorkbook(new Uint8Array(readFileSync(source)));
    expect(model.sheets[0]!.pageSetup).toMatchObject({ orientation: 'landscape', paperSize: 9, scale: 90, fitToPage: true, rowBreaks: [3], colBreaks: [2] });

    const copy = `${folder}print-foreign-roundtrip.xlsx`;
    mkdirSync(dirname(copy), { recursive: true });
    writeFileSync(copy, await writeWorkbook(model));
    run('foreign', copy);
  });

  it('exports a PDF the platform renderer opens', async () => {
    const model = createEmptyWorkbook({ firstSheetName: 'Ventes' });
    const sheet = model.sheets[0]!;
    for (let row = 1; row <= 60; row += 1) setCellValue(sheet, `A${row}`, `ligne ${row}`);
    setPageSetup(sheet, { headerFooter: { oddHeader: '&C&A', oddFooter: '&CPage &P' } });
    const result = workbookToPdf(model, { fileName: 'budget.xlsx' });
    expect(result.pageCount).toBe(2);

    mkdirSync(folder, { recursive: true });
    const path = `${folder}print-export.pdf`;
    writeFileSync(path, result.bytes);
    const rendered = spawnSync(pythonPath, [verifierPath, 'render', path, String(result.pageCount)], { encoding: 'utf8' });
    // Status 2 means this system has no renderer: nothing to check, not a failure.
    expect([0, 2], rendered.stdout + rendered.stderr).toContain(rendered.status);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips page setup verification without the private venv', () => {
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
