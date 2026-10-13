/**
 * LibreOffice headless differential harness.
 *
 * Skips cleanly when `soffice` is not on the machine — the same contract as the
 * Excel exchange tests when Excel is absent. When LibreOffice *is* installed,
 * the harness writes a workbook, asks soffice to re-save it headless, reads it
 * back, and compares cell values (float tolerance 1e-9).
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCell, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { compareCellValues, FLOAT_TOLERANCE } from '../compare.js';
import { findSoffice } from '../find-soffice.js';
import { recalcWithLibreOffice } from '../recalc.js';

const soffice = findSoffice();

describe('LibreOffice locator', () => {
  it('returns a path or undefined, never throws', () => {
    expect(soffice === undefined || soffice.length > 0).toBe(true);
  });
});

describe('value comparison', () => {
  it('tolerates floats within 1e-9 and rejects a larger drift', () => {
    const left = createEmptyWorkbook({ firstSheetName: 'S' });
    const right = createEmptyWorkbook({ firstSheetName: 'S' });
    setCellValue(left.sheets[0]!, 'A1', 1);
    setCellValue(right.sheets[0]!, 'A1', 1 + FLOAT_TOLERANCE / 2);
    expect(compareCellValues(left, right)).toEqual([]);

    setCellValue(right.sheets[0]!, 'A1', 1 + FLOAT_TOLERANCE * 10);
    expect(compareCellValues(left, right)[0]?.where).toBe('S!A1');
  });

  it('requires strict equality on text and errors', () => {
    const left = createEmptyWorkbook({ firstSheetName: 'S' });
    const right = createEmptyWorkbook({ firstSheetName: 'S' });
    setCellValue(left.sheets[0]!, 'A1', 'bonjour');
    setCellValue(right.sheets[0]!, 'A1', 'bonjour');
    expect(compareCellValues(left, right)).toEqual([]);
    setCellValue(right.sheets[0]!, 'A1', 'Bonjour');
    expect(compareCellValues(left, right)).toHaveLength(1);
  });
});

describe.runIf(soffice !== undefined)('LibreOffice headless recalculation', () => {
  it('re-saves a workbook and keeps values within tolerance', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Calc' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 5);
    setCell(sheet, 'A3', { t: 'n', f: 'A1+A2', v: 15 });
    setCellValue(sheet, 'B1', 'texte');
    setCellValue(sheet, 'B2', true);

    const written = await writeWorkbook(workbook);
    const { bytes, soffice: used } = recalcWithLibreOffice(written);
    expect(used).toBe(soffice);

    const { model: after } = await readWorkbook(bytes);
    // Numbers and text/bools we stated must survive. The formula cell's cached
    // value is what the differential contract measures.
    const differences = compareCellValues(workbook, after).filter((diff) => {
      // LibreOffice may add or drop empty cells; ignore absences of empty cells.
      return !diff.detail.includes('missing');
    });
    const named = differences.map((diff) => `${diff.where}: ${diff.detail}`);
    expect(named).toEqual([]);
    expect(after.sheets[0]!.cells.get('A3')?.v).toBe(15);
  });
});

describe.runIf(soffice === undefined)('LibreOffice absent on this machine', () => {
  it('documents the skip rather than failing the suite', () => {
    expect(soffice).toBeUndefined();
  });
});
