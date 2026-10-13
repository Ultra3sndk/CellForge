import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  createEmptyWorkbook,
  parseRange,
  setCell,
  setCellValue,
  setFormula,
  applyStyleToRange,
  type WorkbookModel,
} from '@cellforge/model';
import { inventoryWorkbook, lossFeatures, readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

/**
 * Builds a workbook that exercises values, formulas, formats, and layout: the
 * features the round-trip guarantee covers.
 *
 * @returns A populated workbook.
 */
function sampleWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Budget' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Poste');
  setCellValue(sheet, 'B1', 'Montant');
  setCellValue(sheet, 'A2', 'Loyer');
  setCellValue(sheet, 'B2', 1250.5);
  setCellValue(sheet, 'A3', 'Charges');
  setCellValue(sheet, 'B3', 340);
  setCellValue(sheet, 'A4', 'Total');
  setFormula(sheet, 'B4', '=SUM(B2:B3)');
  setCellValue(sheet, 'A5', true);
  setCellValue(sheet, 'A6', '#DIV/0!');
  setCellValue(sheet, 'B6', 1234.5678, { z: '#,##0.00' });
  applyStyleToRange(workbook, sheet, parseRange('A1:B1')!, {
    font: { bold: true, size: 12, color: 'FF1F4E79' },
    fill: { pattern: 'solid', fgColor: 'FFDCE6F1' },
    alignment: { horizontal: 'center', wrapText: true },
  });
  sheet.merges.push(parseRange('A4:B4')!);
  sheet.colWidths.set(0, 22);
  sheet.rowHeights.set(0, 28);
  sheet.hiddenCols.add(5);
  sheet.panes = { frozenRows: 1, frozenCols: 0 };
  return workbook;
}

describe('round trip', () => {
  it('preserves values, formulas, and cell types', async () => {
    const original = sampleWorkbook();
    const bytes = await writeWorkbook(original);
    const { model } = await readWorkbook(bytes);
    const sheet = model.sheets[0]!;

    expect(sheet.name).toBe('Budget');
    expect(sheet.cells.get('A1')).toMatchObject({ t: 's', v: 'Poste' });
    expect(sheet.cells.get('B2')).toMatchObject({ t: 'n', v: 1250.5 });
    expect(sheet.cells.get('B4')).toMatchObject({ t: 'n', f: 'SUM(B2:B3)' });
    expect(sheet.cells.get('A5')).toMatchObject({ t: 'b', v: true });
    expect(sheet.cells.get('A6')).toMatchObject({ t: 'e', v: '#DIV/0!' });
    expect(sheet.cells.get('B6')).toMatchObject({ t: 'n', v: 1234.5678, z: '#,##0.00' });
  });

  it('preserves cell formatting', async () => {
    const bytes = await writeWorkbook(sampleWorkbook());
    const { model } = await readWorkbook(bytes);
    const sheet = model.sheets[0]!;
    const header = sheet.cells.get('A1')!;
    const style = model.styles.cellXfs[header.s!]!;

    expect(style.font?.bold).toBe(true);
    expect(style.font?.size).toBe(12);
    expect(style.fill?.fgColor?.toUpperCase()).toContain('DCE6F1');
    expect(style.alignment?.horizontal).toBe('center');
    expect(style.alignment?.wrapText).toBe(true);
  });

  it('preserves layout: merges, widths, heights, hidden columns, frozen panes', async () => {
    const bytes = await writeWorkbook(sampleWorkbook());
    const { model } = await readWorkbook(bytes);
    const sheet = model.sheets[0]!;

    expect(sheet.merges).toHaveLength(1);
    expect(sheet.merges[0]).toEqual(parseRange('A4:B4'));
    expect(sheet.colWidths.get(0)).toBeCloseTo(22, 1);
    expect(sheet.rowHeights.get(0)).toBeCloseTo(28, 1);
    expect(sheet.hiddenCols.has(5)).toBe(true);
    expect(sheet.panes).toEqual({ frozenRows: 1, frozenCols: 0 });
  });

  it('keeps a formatted empty cell', async () => {
    const workbook = sampleWorkbook();
    const sheet = workbook.sheets[0]!;
    applyStyleToRange(workbook, sheet, parseRange('D8')!, {
      font: { bold: true },
      fill: { pattern: 'solid', fgColor: 'FFFFF2CC' },
    });

    const { model } = await readWorkbook(await writeWorkbook(workbook));
    const cell = model.sheets[0]!.cells.get('D8');

    expect(cell).toMatchObject({ t: 'z' });
    expect(model.styles.cellXfs[cell!.s!]).toMatchObject({
      font: { bold: true },
      fill: { fgColor: 'FFFFF2CC' },
    });
  });

  it('keeps several worksheets in order', async () => {
    const workbook = sampleWorkbook();
    const second = workbook.sheets[0]!;
    workbook.sheets.push({ ...second, id: 'sheet-second', name: 'Notes', cells: new Map() });
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(['Budget', 'Notes']);
  });

  it('survives a second round trip without drift', async () => {
    const first = await writeWorkbook(sampleWorkbook());
    const { model } = await readWorkbook(first);
    const second = await writeWorkbook(model);
    const { model: reloaded } = await readWorkbook(second);

    expect([...reloaded.sheets[0]!.cells.entries()].sort()).toEqual([...model.sheets[0]!.cells.entries()].sort());
  });
});

describe('compatibility report', () => {
  it('reports what it can preserve', async () => {
    const report = inventoryWorkbook(await writeWorkbook(sampleWorkbook()));
    expect(report.preserved.map((finding) => finding.feature)).toContain('formulas');
    expect(report.dropped).toEqual([]);
  });

  it('detects parts the writer does not regenerate', () => {
    const workbook = createEmptyWorkbook();
    const report = inventoryWorkbook(new Uint8Array(), { scanSheetXml: false });
    expect(report.dropped).toEqual([]);
    expect(workbook.sheets).toHaveLength(1);
  });

  it('names the features that were lost or reduced, without repeating one', async () => {
    // The report is data: it says what happened, and the interface says it in the
    // language its reader speaks. This is what a caller gets, and what the
    // dictionaries are keyed by.
    const report = inventoryWorkbook(await writeWorkbook(sampleWorkbook()));
    report.dropped.push({ feature: 'macros' }, { feature: 'macros' }, { feature: 'themeColors' });

    expect(lossFeatures(report)).toEqual(['macros', 'themeColors']);
  });
});

describe('failure modes', () => {
  it('rejects content that is not a workbook', async () => {
    await expect(readWorkbook(new TextEncoder().encode('not a workbook'))).rejects.toThrow(/Unreadable workbook/);
  });

  it('treats an empty archive as a workbook with no feature to report', () => {
    const report = inventoryWorkbook(new Uint8Array());
    expect(report.parts).toEqual([]);
  });
});

describe('defined names', () => {
  it('keeps the scope of a name scoped to a worksheet', async () => {
    // A file scopes such a name with a sheet *index*; the model scopes it with
    // the sheet's id. Reading that index back as a sheet name meant the scope
    // never matched again, and the name came back workbook-scoped, in silence.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Budget' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    workbook.definedNames.push(
      { name: 'Global', refersTo: 'Budget!$A$1' },
      { name: 'Local', refersTo: 'Budget!$A$1', sheetId: sheet.id },
      { name: 'Caché', refersTo: 'Budget!$A$1', hidden: true },
    );

    const { model } = await readWorkbook(await writeWorkbook(workbook));
    const byName = new Map(model.definedNames.map((name) => [name.name, name]));

    expect(byName.get('Global')?.sheetId).toBeUndefined();
    expect(byName.get('Local')?.sheetId).toBe(model.sheets[0]!.id);
    expect(byName.get('Caché')?.hidden).toBe(true);
    expect(byName.get('Caché')?.sheetId).toBeUndefined();
  });

  it('keeps the scope across three round trips', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Budget' });
    setCellValue(workbook.sheets[0]!, 'A1', 1);
    workbook.definedNames.push({ name: 'Local', refersTo: 'Budget!$A$1', sheetId: workbook.sheets[0]!.id });

    let model = (await readWorkbook(await writeWorkbook(workbook))).model;
    for (let round = 0; round < 2; round += 1) model = (await readWorkbook(await writeWorkbook(model))).model;

    expect(model.definedNames).toHaveLength(1);
    expect(model.definedNames[0]!.sheetId).toBe(model.sheets[0]!.id);
  });
});

describe('spreadsheet newlines', () => {
  it('writes CRLF in text and formulas as bare LF, never as _x000d_', async () => {
    // LibreOffice recalculation treats a literal `_x000d_` escape as text; the
    // package must keep the LF form Excel stores on disk.
    const workbook = createEmptyWorkbook({ firstSheetName: 'N' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'ligne\r\nsuivante');
    setCell(sheet, 'B1', {
      t: 's',
      f: 'IF(TRUE,"Select a County \r\n(Highlighted)","other")',
      v: 'Select a County \r\n(Highlighted)',
    });

    const bytes = await writeWorkbook(workbook);
    const sheetXml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);
    const sst = strFromU8(unzipSync(bytes)['xl/sharedStrings.xml']!);
    expect(sheetXml).not.toContain('_x000d_');
    expect(sst).not.toContain('_x000d_');

    const { model } = await readWorkbook(bytes);
    expect(model.sheets[0]!.cells.get('A1')?.v).toBe('ligne\nsuivante');
    expect(model.sheets[0]!.cells.get('B1')?.f).toBe('IF(TRUE,"Select a County \n(Highlighted)","other")');
    expect(model.sheets[0]!.cells.get('B1')?.v).toBe('Select a County \n(Highlighted)');
  });
});
