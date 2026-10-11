/**
 * The sheet a workbook opens on.
 *
 * It has to be one a reader can show. A model whose active sheet is hidden — the
 * drawn workbooks used to produce those — was written as a file that stated
 * `activeTab` on the hidden sheet *and* `tabSelected` on a visible one, and the
 * two readings disagreed: the workbook came back opening somewhere else.
 */

import { describe, expect, it } from 'vitest';

import { addSheet, createEmptyWorkbook, setCellValue, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

/**
 * Builds a workbook whose first sheet is hidden.
 *
 * @param activeSheet Sheet the model claims to open on.
 * @returns The workbook.
 */
function workbookWithHiddenFirst(activeSheet: number): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Masquée' });
  const first = workbook.sheets[0]!;
  setCellValue(first, 'A1', 1);
  first.visibility = 'hidden';
  const second = addSheet(workbook, 'Visible');
  setCellValue(second, 'A1', 2);
  // The invariant is about what a file can state, so a hidden first sheet and an
  // active sheet of 0 are exactly the state being tested.
  workbook.activeSheet = activeSheet;
  return workbook;
}

describe('the active sheet', () => {
  it('is kept when the model names a visible sheet', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithHiddenFirst(1)));
    expect(model.activeSheet).toBe(1);
  });

  it('moves to a visible sheet when the model names a hidden one', async () => {
    // A model that says "open on the hidden sheet" is stating something no reader
    // can do; the file says what every reader would show.
    const { model } = await readWorkbook(await writeWorkbook(workbookWithHiddenFirst(0)));

    expect(model.activeSheet).toBe(1);
    expect(model.sheets[model.activeSheet]!.visibility).toBe('visible');
  });

  it('opens on the first visible sheet when every sheet is hidden', async () => {
    // Nothing can be shown, so the file states the first sheet rather than
    // nothing at all: a reader with no hint picks the first one anyway.
    const workbook = workbookWithHiddenFirst(1);
    workbook.sheets[1]!.visibility = 'hidden';
    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.activeSheet).toBe(0);
  });
});
