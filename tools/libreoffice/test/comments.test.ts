/**
 * LibreOffice headless re-save of a workbook that holds a note.
 *
 * Skips when soffice is absent. When present, asks LibreOffice to convert the
 * file and checks that the note text survives — LibreOffice writes its own
 * comments part, so the one that comes back is carried, not lifted.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue, setComment } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { findSoffice } from '../find-soffice.js';
import { recalcWithLibreOffice } from '../recalc.js';

const soffice = findSoffice();

describe.runIf(soffice !== undefined)('LibreOffice comment round-trip', () => {
  it('keeps a note after a headless re-save', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'B2', 10);
    setComment(sheet, 'B2', 'Note LibreOffice', { author: 'Claire' });

    const { bytes } = recalcWithLibreOffice(await writeWorkbook(workbook));
    const { model } = await readWorkbook(bytes);
    const lifted = model.sheets[0]?.comments?.some((comment) => comment.text.includes('Note LibreOffice')) === true;
    const carried = [...model.preservedParts.entries()].some(
      ([name, content]) => /^xl\/comments\d+\.xml$/.test(name) && new TextDecoder().decode(content).includes('Note LibreOffice'),
    );
    expect(lifted || carried).toBe(true);
  });
});

describe.runIf(soffice === undefined)('LibreOffice absent', () => {
  it('skips the comment harness', () => {
    expect(soffice).toBeUndefined();
  });
});
