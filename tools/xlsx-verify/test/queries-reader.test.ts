/**
 * openpyxl and zipfile on saved imports: what CellForge writes for a query is a
 * well-formed custom XML part that a strict reader finds, and the workbook still loads.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import { addQuery, createEmptyWorkbook, createQuery } from '@cellforge/model';
import { querySourceFor, refreshQuery, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_queries.py', import.meta.url));
const writtenPath = fileURLToPath(new URL('../../../.cache/verify/queries-written.xlsx', import.meta.url));
const fixturesPath = new URL('../../../packages/xlsx-io/test/fixtures/queries/', import.meta.url);

describe.runIf(exists(pythonPath))('openpyxl query verification', () => {
  it('writes the definition as a reachable custom XML part and the result as cells', async () => {
    const model = createEmptyWorkbook({ firstSheetName: 'Résumé' });
    addQuery(
      model,
      createQuery({
        name: 'Ventes',
        source: querySourceFor('ventes.csv'),
        steps: [{ kind: 'selectColumns', columns: ['Région'] }],
        load: { sheet: 'Ventes' },
      }),
    );
    addQuery(model, createQuery({ name: 'Commandes', source: querySourceFor('commandes.json'), load: { sheet: 'Commandes' } }));
    const result = await refreshQuery(model, 'Commandes', {
      readText: (location) => readFileSync(new URL(location, fixturesPath), 'utf8'),
    }, { refreshedAt: '2026-02-03T04:05:06Z' });
    expect(result.status).toBe('refreshed');

    mkdirSync(dirname(writtenPath), { recursive: true });
    writeFileSync(writtenPath, await writeWorkbook(model));
    const checked = spawnSync(pythonPath, [verifierPath, 'check', writtenPath], { encoding: 'utf8' });
    expect(checked.status, checked.stdout + checked.stderr).toBe(0);
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips query verification without the private venv', () => {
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
