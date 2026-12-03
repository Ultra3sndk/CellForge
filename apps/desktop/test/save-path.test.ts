/**
 * Where a save writes, and under what name.
 *
 * Two defects are pinned here, both found by reading the save path rather than
 * by a failing test — which is why they are written down now.
 *
 * Pressing Save on a workbook that carries macros wrote over it: this writer
 * produces a plain `.xlsx`, so the macros were gone for good, and the notice
 * saying so arrived *after* the file had been replaced. And Save As built its
 * name by appending `.xlsx` to whatever the document was called, so
 * `budget.xlsm` was offered as `budget.xlsm.xlsx`.
 */

import { describe, expect, it } from 'vitest';

import {
  holdsMacros,
  overwritesInPlace,
  suggestedCsvName,
  suggestedPdfName,
  suggestedWorkbookName,
} from '../src/renderer/save-path.js';

describe('a workbook this writer cannot write back', () => {
  it('is recognised whatever the macro extension', () => {
    for (const name of ['budget.xlsm', 'BUDGET.XLSM', 'book.xlsb', 'modele.xltm', 'addin.xlam']) {
      expect(holdsMacros(`/tmp/${name}`), name).toBe(true);
    }
    for (const name of ['budget.xlsx', 'modele.xltx', 'notes.txt']) {
      expect(holdsMacros(`/tmp/${name}`), name).toBe(false);
    }
  });

  it('is never written over', () => {
    // The ordinary case: an opened workbook is saved where it came from.
    expect(overwritesInPlace('/tmp/budget.xlsx', false)).toBe(true);
    // A macro workbook is not, and the only way not to destroy the macros is to
    // leave the file alone.
    expect(overwritesInPlace('/tmp/budget.xlsm', false)).toBe(false);
    // Save As never writes in place: that is what the command means.
    expect(overwritesInPlace('/tmp/budget.xlsx', true)).toBe(false);
    // A document that came from nowhere has no path to reuse.
    expect(overwritesInPlace(undefined, false)).toBe(false);
  });

  it('is offered as a copy whose name says what it is', () => {
    expect(suggestedWorkbookName('budget.xlsm')).toBe('budget.xlsx');
    expect(suggestedWorkbookName('budget.xlsx')).toBe('budget.xlsx');
    expect(suggestedWorkbookName('modele.xltm')).toBe('modele.xlsx');
    // A document with no extension, and one whose name merely ends in the
    // letters: neither gets a second extension.
    expect(suggestedWorkbookName('Sans titre')).toBe('Sans titre.xlsx');
    expect(suggestedWorkbookName('classeur.xlsm.bak')).toBe('classeur.xlsm.bak.xlsx');
  });

  it('replaces any workbook extension cleanly when suggesting a CSV export name', () => {
    expect(suggestedCsvName('budget.xlsx')).toBe('budget.csv');
    expect(suggestedCsvName('budget.xlsm')).toBe('budget.csv');
    expect(suggestedCsvName('budget.xlsb')).toBe('budget.csv');
    expect(suggestedCsvName('modele.xltx')).toBe('modele.csv');
    expect(suggestedCsvName('modele.xltm')).toBe('modele.csv');
    expect(suggestedCsvName('addin.xlam')).toBe('addin.csv');
    expect(suggestedCsvName('Sans titre')).toBe('Sans titre.csv');
  });

  it('replaces any workbook extension cleanly when suggesting a PDF export name', () => {
    expect(suggestedPdfName('budget.xlsx')).toBe('budget.pdf');
    expect(suggestedPdfName('budget.xlsm')).toBe('budget.pdf');
    expect(suggestedPdfName('Sans titre')).toBe('Sans titre.pdf');
  });
});
