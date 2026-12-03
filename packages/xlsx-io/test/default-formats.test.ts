/**
 * Default formats stated for a whole row (`<row s="N" customFormat="1">`) or
 * column (`<col min=".." max=".." style="N"/>`).
 *
 * Valid default formats are carried in `SheetModel.rowStyles` and
 * `SheetModel.colStyles`, interned into `WorkbookModel.styles.cellXfs`, and
 * written back cleanly on save without emitting a `defaultFormats` warning.
 * A dangling or out-of-range style index still surfaces `defaultFormats` so
 * nothing is ever dropped in silence.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, internStyle, resolveStyle, setCellValue } from '@cellforge/model';
import { lossFeatures, readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/**
 * Builds a workbook with a real style at `xf[1]` (bold font) plus optional XML edits.
 */
async function workbookWith(edit: (part: string) => string): Promise<Uint8Array> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'titre');
  const boldIdx = internStyle(workbook.styles, { font: { bold: true } });
  sheet.cells.get('A1')!.s = boldIdx;
  setCellValue(sheet, 'A3', 'ligne');
  const bytes = await writeWorkbook(workbook);
  return withPart(bytes, 'xl/worksheets/sheet1.xml', edit);
}

describe('row and column default formats round-trip', () => {
  it('preserves a styled row across read and write without reporting a loss', async () => {
    const file = await workbookWith((part) => part.replace(/<row r="3"/, '<row r="3" s="1" customFormat="1"'));
    const { model, report } = await readWorkbook(file);

    expect(lossFeatures(report)).not.toContain('defaultFormats');
    const rowStyleIdx = model.sheets[0]!.rowStyles?.get(2);
    expect(rowStyleIdx).toBeDefined();
    expect(resolveStyle(model, rowStyleIdx).font?.bold).toBe(true);

    const rewritten = await writeWorkbook(model);
    const sheetXml = partOf(rewritten, 'xl/worksheets/sheet1.xml');
    const row3 = /<row\b[^>]*\br="3"[^>]*>/.exec(sheetXml)?.[0];
    expect(row3).toBeDefined();
    expect(row3).toMatch(/\bs="\d+"/);
    expect(row3).toContain('customFormat="1"');

    const reread = await readWorkbook(rewritten);
    expect(resolveStyle(reread.model, reread.model.sheets[0]!.rowStyles?.get(2)).font?.bold).toBe(true);
  });

  it('preserves a styled column across read and write without reporting a loss', async () => {
    const file = await workbookWith((part) =>
      part.replace(/<sheetData>/, '<cols><col min="2" max="3" width="14" customWidth="1" style="1"/></cols><sheetData>'),
    );
    const { model, report } = await readWorkbook(file);

    expect(lossFeatures(report)).not.toContain('defaultFormats');
    expect(resolveStyle(model, model.sheets[0]!.colStyles?.get(1)).font?.bold).toBe(true);
    expect(resolveStyle(model, model.sheets[0]!.colStyles?.get(2)).font?.bold).toBe(true);

    const rewritten = await writeWorkbook(model);
    const sheetXml = partOf(rewritten, 'xl/worksheets/sheet1.xml');
    expect(sheetXml).toMatch(/<col[^>]*min="2"[^>]*max="3"[^>]*style="\d+"/);

    const reread = await readWorkbook(rewritten);
    expect(resolveStyle(reread.model, reread.model.sheets[0]!.colStyles?.get(1)).font?.bold).toBe(true);
    expect(resolveStyle(reread.model, reread.model.sheets[0]!.colStyles?.get(2)).font?.bold).toBe(true);
  });

  it('says nothing about a file that states no row or column default format', async () => {
    const { model, report } = await readWorkbook(await workbookWith((part) => part));

    expect(lossFeatures(report)).not.toContain('defaultFormats');
    expect(model.sheets[0]!.rowStyles).toBeUndefined();
    expect(model.sheets[0]!.colStyles).toBeUndefined();
  });

  it('still reports defaultFormats when a row or column references a missing xf index', async () => {
    const file = await workbookWith((part) => part.replace(/<row r="3"/, '<row r="3" s="99" customFormat="1"'));
    const { report } = await readWorkbook(file);

    expect(lossFeatures(report)).toContain('defaultFormats');
    expect(lossFeatures(report).filter((feature) => feature === 'defaultFormats')).toHaveLength(1);
  });
});
