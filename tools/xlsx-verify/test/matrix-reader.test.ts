/**
 * What this application writes, read by an independent implementation.
 *
 * Round 8 ran one direction — a foreign writer, our reader. This is the mirror:
 * the eight workbooks of the reference matrix are written by this project and
 * handed to `openpyxl`, which has to find values, errors, dates, formulas, the
 * style axes, the worksheet layout, sheet visibility, the active tab, defined
 * names, and the elements and parts the model carries without interpreting.
 *
 * A negative case keeps the verifier honest: a matrix whose structure was
 * stripped on purpose has to be rejected, or "150 expectations" would only mean
 * that 150 comparisons happened.
 */

import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { writeWorkbook } from '@cellforge/xlsx-io';
import { beforeAll, describe, expect, it } from 'vitest';

import { referenceWorkbooks } from '../../corpus/matrix.js';

/** Interpreter of the private environment. */
const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));

/** Verifier script. */
const verifierPath = fileURLToPath(new URL('../verify_matrix.py', import.meta.url));

/** Where the matrix is written for the verifier to read. */
const matrixDirectory = fileURLToPath(new URL('../../../.cache/verify/matrix/', import.meta.url));

/** Where the deliberately degraded matrix is written. */
const degradedDirectory = fileURLToPath(new URL('../../../.cache/verify/matrix-degraded/', import.meta.url));

/** Probe for the environment, so an absent one skips rather than fails. */
const probe = existsSync(pythonPath)
  ? spawnSync(pythonPath, ['-c', 'import openpyxl'], { encoding: 'utf8' })
  : undefined;

/** Whether an independent reader can run here. */
const available = probe !== undefined && probe.status === 0;

/**
 * Runs the verifier over a directory.
 *
 * @param directory Directory holding the workbooks.
 * @returns The exit status and the combined output.
 */
function verify(directory: string): { status: number | null; output: string } {
  const result = spawnSync(pythonPath, [verifierPath, directory], { encoding: 'utf8' });
  return { status: result.status, output: `${result.stdout ?? ''}${result.stderr ?? ''}`.trim() };
}

describe.skipIf(!available)('files this application writes, read elsewhere', () => {
  beforeAll(async () => {
    for (const directory of [matrixDirectory, degradedDirectory]) {
      rmSync(directory, { recursive: true, force: true });
      mkdirSync(directory, { recursive: true });
    }
    for (const { name, workbook } of referenceWorkbooks()) {
      const bytes = await writeWorkbook(workbook);
      writeFileSync(`${matrixDirectory}${name}.xlsx`, bytes);

      // The same workbooks, with the structure stripped: the defaults reset, the
      // visibility forced, the grouping dropped.
      if (name !== 'structure' && name !== 'feuilles') {
        writeFileSync(`${degradedDirectory}${name}.xlsx`, bytes);
        continue;
      }
      const stripped = structuredClone(workbook);
      for (const sheet of stripped.sheets) {
        sheet.defaultColWidth = 8.43;
        sheet.defaultRowHeight = 15;
        sheet.visibility = 'visible';
        sheet.rowLevels.clear();
        sheet.colLevels.clear();
        sheet.hiddenRows.clear();
        sheet.hiddenCols.clear();
      }
      stripped.activeSheet = 0;
      writeFileSync(`${degradedDirectory}${name}.xlsx`, await writeWorkbook(stripped));
    }
  });

  it('finds in the written matrix everything the model held', () => {
    const { status, output } = verify(matrixDirectory);

    if (status !== 0) throw new Error(`openpyxl rejected the matrix:\n${output}`);
    expect(output).toMatch(/^OK: \d+ matrix expectations verified/);
  });

  it('rejects a matrix whose structure was stripped', () => {
    const { status, output } = verify(degradedDirectory);

    expect(status).not.toBe(0);
    expect(output).toContain('FAIL:');
    // The verifier has to name what went missing, not merely fail.
    expect(output).toContain('structure default column width');
    expect(output).toContain('feuilles visibility');
    expect(output).toContain('structure row outline 5');
    expect(output).toContain('feuilles onglet actif');
  });
});
