/**
 * Tests for searching a document.
 *
 * The interesting cases are the ones a user meets on the second keystroke: the
 * match the search is standing on, the wrap back to the top, the cell whose value
 * and appearance differ, and the sheets nobody can be shown.
 */

import { createEmptyWorkbook, setCellValue, type WorkbookModel } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { displayTextOf, findAll, findNext } from '../src/search.js';

/**
 * Builds a one-sheet workbook from cell values written in the order given.
 *
 * @param cells Values to write, keyed by A1 address.
 * @returns The workbook, with its single sheet named `Feuille`.
 */
function workbookOf(cells: Record<string, string | number | boolean>): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  for (const [key, value] of Object.entries(cells)) setCellValue(sheet, key, value);
  return workbook;
}

describe('displayTextOf', () => {
  it('prefers the text the cell was last shown with', () => {
    // A date keeps a serial number and a format; only `w` says what was displayed.
    const workbook = workbookOf({ A1: 45_000 });
    const cell = workbook.sheets[0]!.cells.get('A1')!;
    cell.w = '15/03/2023';
    expect(displayTextOf(cell)).toBe('15/03/2023');
  });

  it('falls back to the value when no display text was recorded', () => {
    const workbook = workbookOf({ A1: 1250.5, A2: 'texte', A3: true });
    const sheet = workbook.sheets[0]!;
    expect(displayTextOf(sheet.cells.get('A1')!)).toBe('1250.5');
    expect(displayTextOf(sheet.cells.get('A2')!)).toBe('texte');
    expect(displayTextOf(sheet.cells.get('A3')!)).toBe('TRUE');
  });

  it('is empty for a cell that only carries a style', () => {
    expect(displayTextOf({ t: 'n', s: 3 })).toBe('');
  });
});

describe('findAll', () => {
  it('returns nothing for an empty query', () => {
    expect(findAll(workbookOf({ A1: 'alpha' }), '')).toEqual([]);
  });

  it('ignores case unless asked not to', () => {
    const workbook = workbookOf({ A1: 'Alpha' });
    expect(findAll(workbook, 'alpha')).toHaveLength(1);
    expect(findAll(workbook, 'alpha', { matchCase: true })).toEqual([]);
    expect(findAll(workbook, 'Alpha', { matchCase: true })).toHaveLength(1);
  });

  it('matches part of a cell or the whole of it', () => {
    const workbook = workbookOf({ A1: 'alpha', A2: 'alpha beta' });
    expect(findAll(workbook, 'alpha')).toHaveLength(2);
    expect(findAll(workbook, 'alpha', { entireCell: true })).toHaveLength(1);
  });

  it('finds a match anywhere in the cell, not only at its start', () => {
    expect(findAll(workbookOf({ A1: 'un alpha caché' }), 'alpha')).toHaveLength(1);
  });

  it('reads cells in reading order, whatever order they were written in', () => {
    // Written reversed on purpose: the model stores cells as a map, so the order
    // has to be rebuilt rather than inherited.
    const workbook = workbookOf({ C3: 'cible', A1: 'cible', B2: 'cible', A3: 'cible', C1: 'cible' });
    expect(findAll(workbook, 'cible').map((match) => match.a1)).toEqual(['A1', 'C1', 'B2', 'A3', 'C3']);
  });

  it('finds a cell by the result of its formula, not by the formula', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    const sheet = workbook.sheets[0]!;
    sheet.cells.set('A1', { t: 'n', v: 42, f: '=SOMME(B1:B3)' });
    expect(findAll(workbook, '42')).toHaveLength(1);
    expect(findAll(workbook, 'SOMME')).toEqual([]);
  });

  it('searches every visible sheet in workbook order and leaves hidden ones alone', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Première' });
    const second = workbook.sheets[0]!;
    second.name = 'Seconde';
    const hidden = { ...second, id: 'sheet-hidden', name: 'Masquée', visibility: 'hidden' as const };
    hidden.cells = new Map(second.cells);
    const third = { ...second, id: 'sheet-third', name: 'Troisième', cells: new Map() };
    setCellValue(second, 'A1', 'cible');
    setCellValue(hidden, 'A1', 'cible aussi');
    setCellValue(third, 'B2', 'cible encore');
    workbook.sheets = [second, hidden, third];

    const matches = findAll(workbook, 'cible');
    expect(matches.map((match) => `${match.sheetName}!${match.a1}`)).toEqual([
      'Seconde!A1',
      'Troisième!B2',
    ]);
  });
});

describe('findNext', () => {
  const workbook = workbookOf({ A1: 'cible', B4: 'cible', A9: 'cible' });

  it('starts at the first match when no position is given', () => {
    expect(findNext(workbook, 'cible')).toEqual({
      match: expect.objectContaining({ a1: 'A1' }),
      index: 1,
      total: 3,
      wrapped: false,
    });
  });

  it('moves to the next match, not to the one it is standing on', () => {
    const result = findNext(workbook, 'cible', {}, { sheetId: workbook.sheets[0]!.id, row: 0, col: 0 });
    expect(result?.match.a1).toBe('B4');
    expect(result?.index).toBe(2);
    expect(result?.wrapped).toBe(false);
  });

  it('wraps to the first match and says so', () => {
    const result = findNext(workbook, 'cible', {}, { sheetId: workbook.sheets[0]!.id, row: 8, col: 0 });
    expect(result?.match.a1).toBe('A1');
    expect(result?.index).toBe(1);
    expect(result?.wrapped).toBe(true);
  });

  it('stays on a lone match and reports the wrap', () => {
    const single = workbookOf({ C2: 'cible' });
    const result = findNext(single, 'cible', {}, { sheetId: single.sheets[0]!.id, row: 1, col: 2 });
    expect(result?.match.a1).toBe('C2');
    expect(result?.total).toBe(1);
    expect(result?.wrapped).toBe(true);
  });

  it('carries on from a position that is not itself a match', () => {
    // The user edited the cell the search was standing on: the search resumes
    // from where it was, not from the top of the document.
    const result = findNext(workbook, 'cible', {}, { sheetId: workbook.sheets[0]!.id, row: 4, col: 0 });
    expect(result?.match.a1).toBe('A9');
    expect(result?.wrapped).toBe(false);
  });

  it('returns nothing when the query matches nothing', () => {
    expect(findNext(workbook, 'introuvable')).toBeUndefined();
  });

  it('returns nothing for an empty query, so an empty field does not jump', () => {
    expect(findNext(workbook, '')).toBeUndefined();
  });

  it('crosses sheets in order and then wraps back into the first', () => {
    const first = createEmptyWorkbook({ firstSheetName: 'Un' });
    const one = first.sheets[0]!;
    setCellValue(one, 'A1', 'cible');
    const two = { ...one, id: 'sheet-two', name: 'Deux', cells: new Map() };
    setCellValue(two, 'A1', 'cible');
    first.sheets = [one, two];

    const fromFirst = findNext(first, 'cible', {}, { sheetId: one.id, row: 0, col: 0 });
    expect(fromFirst?.match.sheetName).toBe('Deux');
    expect(fromFirst?.wrapped).toBe(false);

    const fromSecond = findNext(first, 'cible', {}, { sheetId: two.id, row: 0, col: 0 });
    expect(fromSecond?.match.sheetName).toBe('Un');
    expect(fromSecond?.wrapped).toBe(true);
  });

  it('starts from the top when the position names a sheet that is not there', () => {
    const result = findNext(workbook, 'cible', {}, { sheetId: 'disparue', row: 5, col: 5 });
    expect(result?.match.a1).toBe('A1');
  });
});
