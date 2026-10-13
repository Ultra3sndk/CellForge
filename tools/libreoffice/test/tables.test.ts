/**
 * LibreOffice headless re-save of a workbook that holds a structured table.
 *
 * Skips when soffice is absent. When present, asks LibreOffice to convert the
 * file and checks that a table survives — LibreOffice writes its own table part,
 * so the one that comes back is carried, not lifted.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, insertTable, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { findSoffice } from '../find-soffice.js';
import { recalcWithLibreOffice } from '../recalc.js';

const soffice = findSoffice();

describe.runIf(soffice !== undefined)('LibreOffice table round-trip', () => {
  it('keeps a table and its totals formula after a headless re-save', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'A2', 'East');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'A3', 'West');
    setCellValue(sheet, 'B3', 30);
    insertTable(workbook, sheet, { range: 'A1:B4', name: 'LoTable', totalsRow: true });

    const { bytes } = recalcWithLibreOffice(await writeWorkbook(workbook));
    const { model } = await readWorkbook(bytes);
    const lifted = model.sheets[0]?.tables?.some((table) => table.name === 'LoTable') === true;
    const carried = [...model.preservedParts.entries()].some(
      ([name, content]) => name.startsWith('xl/tables/') && new TextDecoder().decode(content).includes('LoTable'),
    );
    expect(lifted || carried).toBe(true);
    expect(model.sheets[0]?.cells.get('B4')?.v).toBe(40);
  });
});

describe.runIf(soffice === undefined)('LibreOffice absent', () => {
  it('skips the table harness', () => {
    expect(soffice).toBeUndefined();
  });
});
