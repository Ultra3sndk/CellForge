/**
 * A format stated for a whole row or column.
 *
 * A sheet can say "every cell of this row that has no format of its own is shown
 * in *this* one", and the statement is a style index into the file's own table.
 * That table is rebuilt on every save, so carrying the index would point at
 * another format — worse than an absent one. What must not happen is the other
 * silence: a file that formats a column and relies on it losing that quietly.
 *
 * These tests pin both halves: the report names it, and the formats really are
 * dropped. If carrying them is ever implemented, the second half fails and the
 * warning has to go with it.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { lossFeatures, readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/** A row that states the format its unstyled cells use. */
const STYLED_ROW = '<row r="3" s="1" customFormat="1"';

/** A column that states the same thing. */
const STYLED_COLUMN = '<col min="2" max="2" width="12" customWidth="1" style="1"/>';

/**
 * Builds a one-cell workbook with the given attributes put into it.
 *
 * @param edit Change to apply to the sheet part.
 * @returns The archive content.
 */
async function workbookWith(edit: (part: string) => string): Promise<Uint8Array> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'titre');
  setCellValue(sheet, 'A3', 'ligne');
  workbook.styles.cellXfs.push({ font: { bold: true } });
  const bytes = await writeWorkbook(workbook);
  return withPart(bytes, 'xl/worksheets/sheet1.xml', edit);
}

describe('reading a default format', () => {
  it('reports a styled row instead of dropping it in silence', async () => {
    const { report } = await readWorkbook(
      await workbookWith((part) => part.replace(/<row r="3"/, STYLED_ROW)),
    );

    expect(lossFeatures(report)).toContain('defaultFormats');
  });

  it('reports a styled column too', async () => {
    const { report } = await readWorkbook(
      await workbookWith((part) => part.replace(/<sheetData>/, `<cols>${STYLED_COLUMN}</cols><sheetData>`)),
    );

    expect(lossFeatures(report)).toContain('defaultFormats');
  });

  it('says nothing about a file that states none', async () => {
    const { report } = await readWorkbook(await workbookWith((part) => part));

    expect(lossFeatures(report)).not.toContain('defaultFormats');
  });

  it('reports it once, however many rows state one', async () => {
    const { report } = await readWorkbook(
      await workbookWith((part) =>
        part.replace(/<row r="1"/, '<row r="1" s="1" customFormat="1"').replace(/<row r="3"/, STYLED_ROW),
      ),
    );

    expect(lossFeatures(report).filter((feature) => feature === 'defaultFormats')).toHaveLength(1);
  });
});

describe('the loss the report describes', () => {
  it('is real: the attributes do not come back', async () => {
    // Written down so that the warning cannot outlive the limitation: implementing
    // the carrying of these indices fails here, and the report entry has to be
    // removed at the same time.
    const file = await workbookWith((part) => part.replace(/<row r="3"/, STYLED_ROW));
    const { model } = await readWorkbook(file);
    const again = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');

    expect(again).not.toMatch(/<row[^>]*\bs="/);
  });
});
