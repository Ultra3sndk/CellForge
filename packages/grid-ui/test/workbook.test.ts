/**
 * The document as a whole, through the grid.
 *
 * The file harnesses cover one sheet at a time, and the smoke tests open
 * documents with a single sheet. What a person actually opens is a workbook with
 * several of them, in an order, some hidden, with a cursor somewhere — and the
 * grid sits between the model and the file on that path too. These tests pin what
 * the conversion gives back, so a change to it cannot quietly flatten a workbook
 * into its first sheet.
 *
 * Both conversions are pure, so all of it runs without a browser.
 */

import { LocaleType, type IWorkbookData } from '@univerjs/core';
import { addSheet, createEmptyWorkbook, setCellValue, type WorkbookModel } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { fromUniverWorkbook, toUniverWorkbook } from '../src/univer-adapter.js';

/**
 * Runs a workbook through the grid and back.
 *
 * @param build Fills the workbook before it is mounted.
 * @returns The workbook the grid would have given back.
 */
function throughTheGrid(build: (workbook: WorkbookModel) => void): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Un' });
  build(workbook);
  const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0.0.0' }) as IWorkbookData;
  return fromUniverWorkbook(snapshot, { previous: workbook });
}

/**
 * Builds the workbook the tests below describe.
 *
 * @param workbook Workbook to fill.
 */
function twoSheets(workbook: WorkbookModel): void {
  const first = workbook.sheets[0]!;
  setCellValue(first, 'A1', 'dans un');
  first.tabColor = 'FFFF0000';
  first.rowHeights.set(0, 30);
  const second = addSheet(workbook, 'Deux');
  setCellValue(second, 'B2', 42);
  second.visibility = 'hidden';
  workbook.activeSheet = 1;
}

describe('the worksheets of a document', () => {
  it('keeps every sheet, in order, with its own contents', () => {
    const back = throughTheGrid(twoSheets);

    expect(back.sheets.map((sheet) => sheet.name)).toEqual(['Un', 'Deux']);
    expect(back.sheets[0]!.cells.get('A1')?.v).toBe('dans un');
    expect(back.sheets[1]!.cells.get('B2')?.v).toBe(42);
  });

  it('keeps what each sheet says about itself', () => {
    const back = throughTheGrid(twoSheets);

    expect(back.sheets[1]!.visibility).toBe('hidden');
    expect(back.sheets[0]!.tabColor).toBe('FFFF0000');
    expect([...back.sheets[0]!.rowHeights]).toEqual([[0, 30]]);
  });

  it('keeps the sheet the workbook opens on', () => {
    // Which tab is in front is written to the file, and the grid is on that path.
    expect(throughTheGrid(twoSheets).activeSheet).toBe(1);
    expect(throughTheGrid((workbook) => setCellValue(workbook.sheets[0]!, 'A1', 'x')).activeSheet).toBe(0);
  });
});

describe('what the grid cannot show', () => {
  it('keeps the cursor the file stated', () => {
    // Univer's snapshot carries no selection, so this survives by being kept
    // rather than by being read back: a view that cannot show where the cursor
    // was must not be able to erase it.
    const back = throughTheGrid((workbook) => {
      workbook.sheets[0]!.selections = [{ pane: 'bottomRight', activeCell: 'C7', sqref: 'C7' }];
    });

    expect(back.sheets[0]!.selections).toEqual([{ pane: 'bottomRight', activeCell: 'C7', sqref: 'C7' }]);
  });

  it('copies the cursor rather than sharing it', () => {
    // Two models pointing at one selection would mean a grid edit reaching back
    // into the document it was loaded from.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Un' });
    workbook.sheets[0]!.selections = [{ activeCell: 'C7' }];
    const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;
    const back = fromUniverWorkbook(snapshot, { previous: workbook });

    expect(back.sheets[0]!.selections).not.toBe(workbook.sheets[0]!.selections);
    expect(back.sheets[0]!.selections![0]).not.toBe(workbook.sheets[0]!.selections![0]);
  });

  it('states no cursor when the file stated none', () => {
    expect(throughTheGrid(twoSheets).sheets[0]!.selections).toBeUndefined();
  });
});

describe('tabColor, bounds, activeSheetId and fallback sheet names', () => {
  it('converts tabColor between OOXML ARGB and Univer #RRGGBB while preserving alpha when unchanged', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Un' });
    workbook.sheets[0]!.tabColor = '80FF0000';
    const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;

    expect(snapshot.sheets[workbook.sheets[0]!.id]!.tabColor).toBe('#FF0000');

    const unchanged = fromUniverWorkbook(snapshot, { previous: workbook });
    expect(unchanged.sheets[0]!.tabColor).toBe('80FF0000');

    snapshot.sheets[workbook.sheets[0]!.id]!.tabColor = '#00ff88';
    const recolored = fromUniverWorkbook(snapshot, { previous: workbook });
    expect(recolored.sheets[0]!.tabColor).toBe('FF00FF88');
  });

  it('expands rowCount and columnCount to cover high-index sizes and hidden rows/columns', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Un' });
    const sheet = workbook.sheets[0]!;
    sheet.rowHeights.set(1500, 24);
    sheet.hiddenRows.add(1800);
    sheet.colWidths.set(80, 15);
    sheet.hiddenCols.add(120);

    const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;
    const univerSheet = snapshot.sheets[sheet.id]!;
    expect(univerSheet.rowCount).toBeGreaterThan(1800);
    expect(univerSheet.columnCount).toBeGreaterThan(120);
  });

  it('resolves activeSheetId against present sheets even when sheetOrder has missing entries', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Un' });
    const second = addSheet(workbook, 'Deux');
    const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;
    snapshot.sheetOrder = ['ghost-id', ...snapshot.sheetOrder];

    const back = fromUniverWorkbook(snapshot, { previous: workbook, activeSheetId: second.id });
    expect(back.activeSheet).toBe(1);
    expect(back.sheets[back.activeSheet]!.id).toBe(second.id);
  });

  it('generates distinct fallback names when multiple snapshot sheets have invalid names', () => {
    const snapshot: IWorkbookData = {
      id: 'wb-1',
      name: 'CellForge',
      appVersion: '0',
      locale: LocaleType.FR_FR,
      styles: {},
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: { id: 's1', name: 'Bad/Name' },
        s2: { id: 's2', name: '' },
      },
    };

    const back = fromUniverWorkbook(snapshot);
    const names = back.sheets.map((sheet) => sheet.name);
    expect(new Set(names).size).toBe(2);
    expect(names).toEqual(['Sheet1', 'Sheet2']);
  });
});
