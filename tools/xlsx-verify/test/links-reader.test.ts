/**
 * openpyxl and external links, in both directions: a link a foreign tool wrote is
 * lifted, refreshed and written back, and openpyxl loads what comes out.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  addExternalLink,
  addSheet,
  createEmptyWorkbook,
  createExternalLink,
  getExternalCell,
  setCellValue,
} from '@cellforge/model';
import { readWorkbook, refreshExternalLinks, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_links.py', import.meta.url));
const foreignPath = fileURLToPath(new URL('../../../.cache/verify/links-foreign.xlsx', import.meta.url));
const writtenPath = fileURLToPath(new URL('../../../.cache/verify/links-written.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl link verification', () => {
  it('lifts a foreign link, refreshes it, adds another and is read back', async () => {
    mkdirSync(dirname(foreignPath), { recursive: true });
    const made = spawnSync(pythonPath, [verifierPath, 'make', foreignPath], { encoding: 'utf8' });
    expect(made.status, made.stdout + made.stderr).toBe(0);

    const { model } = await readWorkbook(new Uint8Array(readFileSync(foreignPath)));
    expect(model.externalLinks).toHaveLength(1);
    const link = model.externalLinks![0]!;
    expect(link.target).toBe('donnees.xlsx');
    expect(link.sheetNames).toEqual(['Prix', 'Autre feuille']);
    expect(getExternalCell(link, 'Prix', 'B2')).toEqual({ ref: 'B2', t: 'n', v: 10 });
    expect(getExternalCell(link, 'Autre feuille', 'C3')?.v).toBe('x & y');
    expect(model.sheets[0]!.cells.get('A1')!.f).toBe('[1]Prix!B2*2');

    // The target moved on: Prix!B2 is 11 now.
    const target = createEmptyWorkbook({ firstSheetName: 'Prix' });
    setCellValue(target.sheets[0]!, 'B2', 11);
    setCellValue(addSheet(target, 'Autre feuille'), 'C3', 'x & y');
    const targetBytes = await writeWorkbook(target);
    const outcomes = await refreshExternalLinks(model, { resolve: () => targetBytes });
    expect(outcomes.map((outcome) => outcome.status)).toEqual(['refreshed']);

    addExternalLink(model, createExternalLink({ target: 'file:///C:/dossier/autre.xlsx', sheetNames: ['Feuil1'] }));
    model.sheets[0]!.cells.set('A4', { t: 'n', v: 0, f: '[2]Feuil1!A1' });

    writeFileSync(writtenPath, await writeWorkbook(model));
    const checked = spawnSync(pythonPath, [verifierPath, 'check', writtenPath], { encoding: 'utf8' });
    expect(checked.status, checked.stdout + checked.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips link verification without the private venv', () => {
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
