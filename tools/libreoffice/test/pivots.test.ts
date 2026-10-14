/**
 * LibreOffice headless re-save of a workbook that holds a pivot table.
 *
 * Skips when soffice is absent. When present, asks LibreOffice to convert the
 * file and checks that our reader still finds the pivot afterwards.
 */

import { describe, expect, it } from 'vitest';

import {
  createEmptyWorkbook,
  createPivotTable,
  refreshPivot,
  setCellValue,
} from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { findSoffice } from '../find-soffice.js';
import { recalcWithLibreOffice } from '../recalc.js';

const soffice = findSoffice();

describe.runIf(soffice !== undefined)('LibreOffice pivot round-trip', () => {
  it('keeps a pivot table after a headless re-save', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'A2', 'East');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'A3', 'West');
    setCellValue(sheet, 'B3', 30);
    const pivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:B3',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'D1',
      name: 'LoPivot',
    });
    refreshPivot(workbook, sheet, pivot);
    sheet.pivots = [pivot];

    const written = await writeWorkbook(workbook);
    const { bytes } = recalcWithLibreOffice(written);
    const { model } = await readWorkbook(bytes);
    const found = model.sheets[0]?.pivots?.[0];
    // LibreOffice may keep the part on the hybrid path or as a modelled pivot.
    const hasModelled = found?.name === 'LoPivot';
    const hasPreserved = [...model.preservedParts.keys()].some((name) => name.includes('pivotTable'));
    expect(hasModelled || hasPreserved).toBe(true);
  });
});

describe.runIf(soffice === undefined)('LibreOffice absent', () => {
  it('skips the pivot harness', () => {
    expect(soffice).toBeUndefined();
  });
});
