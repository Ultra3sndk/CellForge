/**
 * Independent Python + openpyxl verification of Palier 4 OOXML features
 * (stamped sheetProtection with Excel legacy hash, iconSet conditional formatting,
 * xl/threadedComments/ + xl/persons/person.xml, slicers customXml, and pivot
 * calculatedField), including the mandatory negative test case.
 */

import { spawnSync } from 'node:child_process';
import { mkdirSync, writeFileSync } from 'node:fs';
import { dirname } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  addConditionalFormat,
  addPivot,
  addPivotCalculatedField,
  addSlicer,
  addThreadedComment,
  createConditionalFormatRule,
  createEmptyWorkbook,
  createPivotTable,
  createSlicer,
  createThreadedComment,
  protectSheet,
  refreshPivot,
  replyToThreadedComment,
  setThreadedCommentResolved,
  writeRows,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));
const verifierPath = fileURLToPath(new URL('../verify_palier4.py', import.meta.url));
const workbookPath = fileURLToPath(new URL('../../../.cache/verify/palier4.xlsx', import.meta.url));
const negativePath = fileURLToPath(new URL('../../../.cache/verify/palier4-negative.xlsx', import.meta.url));

describe.runIf(exists(pythonPath))('openpyxl Palier 4 verification', () => {
  it('validates sheetProtection, iconSet CF, threadedComments, slicers, and pivot calculatedField in openpyxl', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Palier4' });
    const sheet = wb.sheets[0]!;
    writeRows(sheet, { row: 0, col: 0 }, [
      ['Region', 'Sales', 'Cost'],
      ['North', 300, 150],
      ['South', 200, 80],
    ]);

    protectSheet(sheet, { password: 'Secret42', allowSort: true, allowAutoFilter: true });
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B3',
        kind: 'iconSet',
        iconSet: '3Arrows',
        iconReverse: true,
      }),
    );
    const thread = addThreadedComment(
      sheet,
      createThreadedComment({
        cell: 'B2',
        author: 'Alice',
        text: 'Confirm North sales',
        timestamp: '2026-12-10T10:00:00Z',
      }),
    );
    replyToThreadedComment(sheet, thread.id, {
      author: 'Bob',
      text: 'Confirmed',
      timestamp: '2026-12-10T10:05:00Z',
    });
    setThreadedCommentResolved(sheet, thread.id, true);

    const pivot = createPivotTable(wb, sheet, {
      sourceRange: 'A1:C3',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'E1',
    });
    addPivotCalculatedField(pivot, { name: 'Profit', formula: '[Sales] - [Cost]' });
    addPivot(sheet, pivot);
    refreshPivot(wb, sheet, pivot);

    addSlicer(
      sheet,
      createSlicer(wb, sheet, {
        pivotId: pivot.id,
        field: 'Region',
        name: 'Region Filter',
        selectedValues: ['North'],
      }),
    );

    mkdirSync(dirname(workbookPath), { recursive: true });
    writeFileSync(workbookPath, await writeWorkbook(wb));
    const res = spawnSync(pythonPath, [verifierPath, workbookPath], { encoding: 'utf8' });
    expect(res.status, res.stdout + res.stderr).toBe(0);
  });

  it('fails when Palier 4 artifacts are absent (mandatory negative test)', async () => {
    const broken = createEmptyWorkbook({ firstSheetName: 'Palier4' });
    writeRows(broken.sheets[0]!, { row: 0, col: 0 }, [['Region', 'Sales'], ['North', 300]]);
    mkdirSync(dirname(negativePath), { recursive: true });
    writeFileSync(negativePath, await writeWorkbook(broken));
    const res = spawnSync(pythonPath, [verifierPath, negativePath], { encoding: 'utf8' });
    expect(res.status).toBe(1);
    expect(res.stdout).toContain('protection.sheet active');
    expect(res.stdout).toContain('iconSet CF rule count');
    expect(res.stdout).toContain('cellforge slicers customXml part');
  });
});

describe.runIf(!exists(pythonPath))('openpyxl absent', () => {
  it('skips Palier 4 verification without private venv', () => {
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
