/**
 * Row and column grouping.
 *
 * `xlsx-format` has no notion of an outline level: it neither reads
 * `outlineLevel` from a row or a column nor writes it. Grouping therefore lives
 * entirely in the home-made OOXML layer, in both directions, and these tests
 * hold it there — including the two cases that are easy to get wrong: a grouped
 * row that holds nothing at all, and a grouped column that also carries a width.
 */

import { unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { addSheet, createEmptyWorkbook, setCellValue, type WorkbookModel } from '@cellforge/model';
import {
  structurePlan,
  patchWorkbookArchive,
  readWorkbook,
  writeWorkbook,
  type CompatibilityReport,
} from '@cellforge/xlsx-io';

import { partOf } from './support/archive.js';

/**
 * Builds a workbook with a two-level row group and a column group.
 *
 * Rows 3 and 4 are level 1, row 5 is level 2, and row 8 is level 1 while
 * holding no cell at all. Column B is grouped and widened, column C is grouped
 * and hidden.
 *
 * @returns A grouped workbook.
 */
function groupedWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Groupes' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'titre');
  setCellValue(sheet, 'A3', 1);

  sheet.rowLevels.set(2, 1);
  sheet.rowLevels.set(3, 1);
  sheet.rowLevels.set(4, 2);
  sheet.rowLevels.set(7, 1);

  sheet.colLevels.set(1, 1);
  sheet.colWidths.set(1, 12);
  sheet.colLevels.set(2, 1);
  sheet.hiddenCols.add(2);

  return workbook;
}

/**
 * Creates an empty report.
 *
 * @returns A report with no finding.
 */
function blankReport(): CompatibilityReport {
  return { preserved: [], degraded: [], dropped: [], parts: [] };
}

describe('row and column grouping', () => {
  it('writes the outline level of every grouped row', async () => {
    const sheet = partOf(await writeWorkbook(groupedWorkbook()), 'xl/worksheets/sheet1.xml');

    // Row 3 holds a cell, so the library writes it and the level is added.
    expect(sheet).toContain('<row outlineLevel="1" r="3">');
    // Rows 4 and 5 hold nothing, so they are written by this layer instead.
    // The paired form matters: a reader splits on `</row>`, so a self-closing
    // row is read as part of the row that follows it.
    expect(sheet).toContain('<row r="4" outlineLevel="1"></row>');
    expect(sheet).toContain('<row r="5" outlineLevel="2"></row>');
  });

  it('inserts a grouped row that holds no cell at all', async () => {
    const sheet = partOf(await writeWorkbook(groupedWorkbook()), 'xl/worksheets/sheet1.xml');

    // Row 8 has no cell, no height, and is not hidden, so the library would not
    // write it; only insertion can carry its group.
    expect(sheet).toContain('<row r="8" outlineLevel="1"></row>');
  });

  it('writes the outline level of every grouped column, keeping its width and hidden flag', async () => {
    const sheet = partOf(await writeWorkbook(groupedWorkbook()), 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain('min="2" max="2" width="12" customWidth="1" outlineLevel="1"');
    // Column C is hidden and states no width. Stating one — the library states
    // its own default for every column it names — would hand the column a width
    // the model never had, and the next read would keep it.
    expect(sheet).toContain('min="3" max="3" hidden="1" outlineLevel="1"');
    expect(sheet).not.toContain('9.140625');
  });

  it('states the deepest level of each axis', async () => {
    const sheet = partOf(await writeWorkbook(groupedWorkbook()), 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain('outlineLevelRow="2"');
    expect(sheet).toContain('outlineLevelCol="1"');
  });

  it('carries both axes through a round trip', async () => {
    const { model } = await readWorkbook(await writeWorkbook(groupedWorkbook()));
    const sheet = model.sheets[0]!;

    expect([...sheet.rowLevels]).toEqual([
      [2, 1],
      [3, 1],
      [4, 2],
      [7, 1],
    ]);
    expect([...sheet.colLevels]).toEqual([
      [1, 1],
      [2, 1],
    ]);
    expect(sheet.colWidths.get(1)).toBe(12);
    expect(sheet.hiddenCols.has(2)).toBe(true);
  });

  it('reports no degradation for grouping', async () => {
    const writeReport = blankReport();
    const { report } = await readWorkbook(await writeWorkbook(groupedWorkbook(), { report: writeReport }));

    expect(writeReport.degraded.map((finding) => finding.feature)).not.toContain('outlineGrouping');
    expect(report.degraded.map((finding) => finding.feature)).not.toContain('outlineGrouping');
  });

  it('states no columns and no grouping for a plain sheet, but its defaults', () => {
    const workbook = createEmptyWorkbook();
    setCellValue(workbook.sheets[0]!, 'A1', 1);
    const sheet = workbook.sheets[0]!;
    sheet.colWidths.set(0, 20);
    sheet.defaultColWidth = 12.5;
    sheet.defaultRowHeight = 18;

    const structure = structurePlan(workbook).get(0)!;

    expect([...structure.rowLevels]).toEqual([]);
    expect([...structure.colLevels]).toEqual([]);
    // The width is stated; the hidden flag and the level are not.
    expect([...structure.columns]).toEqual([[0, { width: 20, hidden: false, level: 0 }]]);
    // The defaults are part of the document, so every sheet states them.
    expect(structure.defaultColWidth).toBe(12.5);
    expect(structure.defaultRowHeight).toBe(18);
  });

  it('carries the default dimensions and the active sheet through a round trip', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Première' });
    setCellValue(workbook.sheets[0]!, 'A1', 1);
    workbook.sheets[0]!.defaultColWidth = 12.5;
    workbook.sheets[0]!.defaultRowHeight = 18;
    const second = addSheet(workbook, 'Seconde');
    setCellValue(second, 'A1', 2);
    workbook.activeSheet = 1;

    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.defaultColWidth).toBe(12.5);
    expect(model.sheets[0]!.defaultRowHeight).toBe(18);
    expect(model.activeSheet).toBe(1);
  });

  it('leaves the rest of the archive alone', async () => {
    const workbook = groupedWorkbook();
    const written = await writeWorkbook(workbook);
    const patched = patchWorkbookArchive(written, { structure: structurePlan(workbook) });
    expect(patched).toBeDefined();

    const before = unzipSync(written);
    const after = unzipSync(patched!);
    expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
    for (const [name, part] of Object.entries(before)) {
      if (name === 'xl/worksheets/sheet1.xml') continue;
      expect(after[name]).toEqual(part);
    }
  });

  it('keeps grouping on the sheet that has it', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Première' });
    const second = addSheet(workbook, 'Seconde');
    setCellValue(workbook.sheets[0]!, 'A1', 'un');
    setCellValue(second, 'A1', 'deux');
    second.rowLevels.set(0, 1);

    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.rowLevels.size).toBe(0);
    expect([...model.sheets[1]!.rowLevels]).toEqual([[0, 1]]);
  });

  it('does not let an inserted row swallow the metadata of the row after it', async () => {
    // The inserted row used to be self-closing. A reader splits the sheet data
    // on `</row>`, so the inserted row stayed glued to the one that followed and
    // that row's attributes were read as the inserted row's: a height silently
    // disappeared, with nothing in the report to say so.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Groupes' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    sheet.rowLevels.set(2, 1);
    sheet.rowLevels.set(3, 2);
    sheet.rowHeights.set(4, 22);
    sheet.hiddenRows.add(6);

    const { model } = await readWorkbook(await writeWorkbook(workbook));
    const back = model.sheets[0]!;

    expect([...back.rowLevels]).toEqual([
      [2, 1],
      [3, 2],
    ]);
    expect(back.rowHeights.get(4)).toBe(22);
    expect(back.hiddenRows.has(6)).toBe(true);
  });

  it('survives three consecutive round trips without drift', async () => {
    const first = await readWorkbook(await writeWorkbook(groupedWorkbook()));
    const second = await readWorkbook(await writeWorkbook(first.model));
    const third = await readWorkbook(await writeWorkbook(second.model));

    for (const model of [first.model, second.model, third.model]) {
      expect([...model.sheets[0]!.rowLevels]).toEqual([
        [2, 1],
        [3, 1],
        [4, 2],
        [7, 1],
      ]);
      expect([...model.sheets[0]!.colLevels]).toEqual([
        [1, 1],
        [2, 1],
      ]);
    }
  });
});
