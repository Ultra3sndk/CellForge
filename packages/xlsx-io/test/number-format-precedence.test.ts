/**
 * Which number format a cell ends up with.
 *
 * A cell can state a format of its own (`z`) and its style can state another. The
 * model documents `z` as the format applied to that cell, so it is the more
 * specific of the two statements — and the library this project writes through
 * resolved it the other way round, silently: a cell whose format differed from
 * its style's came back showing the style's.
 *
 * The format the cell states is therefore written by patching the format record
 * the cell points at, and the identifiers below 164, which the format reserves
 * for its own, are left alone.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf } from './support/archive.js';

/**
 * Builds a workbook whose one cell states the given formats.
 *
 * @param cellFormat Format the cell states, when it states one.
 * @param styleFormat Format its style states, when it states one.
 * @returns The workbook.
 */
function workbookWithFormat(cellFormat: string | undefined, styleFormat: string | undefined) {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 0.5);
  const cell = sheet.cells.get('A1')!;
  if (styleFormat !== undefined) {
    cell.s = workbook.styles.cellXfs.length;
    workbook.styles.cellXfs.push({ numFmt: styleFormat });
  }
  if (cellFormat !== undefined) cell.z = cellFormat;
  return workbook;
}

describe('the format a cell states', () => {
  it('wins over the format of its style', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithFormat('0.00%', 'yyyy-mm-dd')));
    const cell = model.sheets[0]!.cells.get('A1')!;

    expect(cell.z ?? model.styles.cellXfs[cell.s ?? 0]?.numFmt).toBe('0.00%');
  });

  it('is written as a format of its own, above the reserved identifiers', async () => {
    const styles = partOf(await writeWorkbook(workbookWithFormat('0.00%', 'yyyy-mm-dd')), 'xl/styles.xml');
    const ids = [...styles.matchAll(/<numFmt numFmtId="(\d+)"/g)].map((match) => Number(match[1]));

    expect(ids.some((id) => id >= 164)).toBe(true);
  });

  it('keeps a style format the cell does not contradict', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithFormat(undefined, 'yyyy-mm-dd')));
    const cell = model.sheets[0]!.cells.get('A1')!;

    expect(model.styles.cellXfs[cell.s ?? 0]?.numFmt).toBe('yyyy-mm-dd');
  });

  it('keeps a cell format its style does not contradict', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithFormat('0.00%', undefined)));
    const cell = model.sheets[0]!.cells.get('A1')!;

    expect(cell.z ?? model.styles.cellXfs[cell.s ?? 0]?.numFmt).toBe('0.00%');
  });

  it('does not add a format when the two agree', async () => {
    const workbook = workbookWithFormat('yyyy-mm-dd', 'yyyy-mm-dd');
    const styles = partOf(await writeWorkbook(workbook), 'xl/styles.xml');

    // The style already states it, and the library writes that one record: adding
    // another for the cell would say the same thing twice, and every save would
    // grow the part a little more.
    expect(styles.match(/<numFmt\b/g) ?? []).toHaveLength(1);
  });

  it('survives three round trips unchanged', async () => {
    let bytes = await writeWorkbook(workbookWithFormat('0.00%', 'yyyy-mm-dd'));
    for (let turn = 0; turn < 3; turn += 1) {
      const { model } = await readWorkbook(bytes);
      bytes = await writeWorkbook(model);
    }
    const { model } = await readWorkbook(bytes);
    const cell = model.sheets[0]!.cells.get('A1')!;

    expect(cell.z ?? model.styles.cellXfs[cell.s ?? 0]?.numFmt).toBe('0.00%');
  });
});
