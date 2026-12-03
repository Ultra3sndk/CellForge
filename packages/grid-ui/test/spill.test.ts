/**
 * What a dynamic array formula typed in the grid becomes in the model.
 *
 * Univer computes FILTER, SORT, UNIQUE, SEQUENCE, XLOOKUP, LET and LAMBDA. It keeps
 * what they spill in its formula data, not in the snapshot, so the adapter is
 * handed the worksheet and records the spill itself: the anchor is marked `D`
 * with its range in `F`, and the cells it filled hold their values.
 */

import { LocaleType, type ICellData, type IWorkbookData } from '@univerjs/core';
import { createEmptyWorkbook, setCell, setCellValue, type WorkbookModel } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { fromUniverWorkbook, toUniverWorkbook, type SpillSource } from '../src/univer-adapter.js';

type Shown = ICellData & { isInArrayFormulaRange?: boolean };

/** A worksheet showing the given cells, the way Univer reports them. */
function worksheetShowing(cells: Record<string, Shown>): SpillSource {
  return {
    getCell(row, col) {
      return cells[`${row},${col}`];
    },
  };
}

/** Snapshot of a model, as the grid would hold it. */
function snapshotOf(model: WorkbookModel): IWorkbookData {
  return toUniverWorkbook(model, { locale: LocaleType.EN_US, appVersion: '0' }) as IWorkbookData;
}

describe('spills typed in the grid', () => {
  it('marks the anchor, records the range, and keeps the spilled values', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    // The grid's snapshot holds the formula and its first value, nothing below.
    setCell(sheet, 'C1', { t: 'n', v: 1, f: 'SEQUENCE(3)' });
    const snapshot = snapshotOf(model);
    const source = worksheetShowing({
      '0,2': { f: '=SEQUENCE(3)', v: 1, t: 2, isInArrayFormulaRange: true },
      '1,2': { v: 2, t: 2, isInArrayFormulaRange: true },
      '2,2': { v: 3, t: 2, isInArrayFormulaRange: true },
    });

    const back = fromUniverWorkbook(snapshot, {
      previous: model,
      spillSources: new Map([[sheet.id, source]]),
    });
    const cells = back.sheets[0]!.cells;

    expect(cells.get('C1')).toMatchObject({ t: 'n', v: 1, f: 'SEQUENCE(3)', D: true, F: 'C1:C3' });
    expect(cells.get('C2')).toEqual({ t: 'n', v: 2 });
    expect(cells.get('C3')).toEqual({ t: 'n', v: 3 });
    expect(cells.get('C4')).toBeUndefined();
  });

  it('reads a two-dimensional spill and text results', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    setCell(sheet, 'B2', { t: 's', v: 'a', f: 'UNIQUE(A1:B2)' });
    const snapshot = snapshotOf(model);
    const source = worksheetShowing({
      '1,1': { f: '=UNIQUE(A1:B2)', v: 'a', t: 1, isInArrayFormulaRange: true },
      '1,2': { v: 'b', t: 1, isInArrayFormulaRange: true },
      '2,1': { v: 'c', t: 1, isInArrayFormulaRange: true },
      '2,2': { v: '#N/A', t: 1, isInArrayFormulaRange: true },
    });

    const cells = fromUniverWorkbook(snapshot, { previous: model, spillSources: new Map([[sheet.id, source]]) }).sheets[0]!
      .cells;

    expect(cells.get('B2')).toMatchObject({ D: true, F: 'B2:C3' });
    expect(cells.get('C2')).toEqual({ t: 's', v: 'b' });
    expect(cells.get('B3')).toEqual({ t: 's', v: 'c' });
    expect(cells.get('C3')).toEqual({ t: 'e', v: '#N/A' });
  });

  it('stops a spill at the next formula, so two neighbours stay two spills', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    setCell(sheet, 'A1', { t: 'n', v: 1, f: 'SEQUENCE(2)' });
    setCell(sheet, 'A3', { t: 'n', v: 10, f: 'SEQUENCE(2,1,10)' });
    const source = worksheetShowing({
      '0,0': { f: '=SEQUENCE(2)', v: 1, t: 2, isInArrayFormulaRange: true },
      '1,0': { v: 2, t: 2, isInArrayFormulaRange: true },
      '2,0': { f: '=SEQUENCE(2,1,10)', v: 10, t: 2, isInArrayFormulaRange: true },
      '3,0': { v: 11, t: 2, isInArrayFormulaRange: true },
    });

    const cells = fromUniverWorkbook(snapshotOf(model), {
      previous: model,
      spillSources: new Map([[sheet.id, source]]),
    }).sheets[0]!.cells;

    expect(cells.get('A1')).toMatchObject({ D: true, F: 'A1:A2' });
    expect(cells.get('A3')).toMatchObject({ D: true, F: 'A3:A4' });
    expect(cells.get('A4')).toEqual({ t: 'n', v: 11 });
  });

  it('records a blocked spill as an error on the anchor alone', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    setCell(sheet, 'C1', { t: 's', v: '#SPILL!', f: 'SEQUENCE(3)' });
    setCellValue(sheet, 'C2', 'x');
    const source = worksheetShowing({
      '0,2': { f: '=SEQUENCE(3)', v: '#SPILL!', t: 1, isInArrayFormulaRange: true },
      '1,2': { v: 'x', t: 1 },
    });

    const cells = fromUniverWorkbook(snapshotOf(model), {
      previous: model,
      spillSources: new Map([[sheet.id, source]]),
    }).sheets[0]!.cells;

    expect(cells.get('C1')).toMatchObject({ t: 'e', v: '#SPILL!', D: true, F: 'C1' });
    expect(cells.get('C2')).toMatchObject({ t: 's', v: 'x' });
  });

  it('leaves a formula the grid did not spill alone', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    setCell(sheet, 'C1', { t: 'n', v: 2, f: 'XLOOKUP(2,A1:A3,A1:A3)' });
    const source = worksheetShowing({ '0,2': { f: '=XLOOKUP(2,A1:A3,A1:A3)', v: 2, t: 2 } });

    const cell = fromUniverWorkbook(snapshotOf(model), { previous: model, spillSources: new Map([[sheet.id, source]]) })
      .sheets[0]!.cells.get('C1');

    expect(cell?.D).toBeUndefined();
    expect(cell?.F).toBeUndefined();
  });

  it('drops the cells of a spill that shrank, and keeps one the user changed', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    setCell(sheet, 'C1', { t: 'n', v: 1, f: 'SEQUENCE(A1)', F: 'C1:C4', D: true });
    setCell(sheet, 'C2', { t: 'n', v: 2 });
    setCell(sheet, 'C3', { t: 'n', v: 3 });
    setCell(sheet, 'C4', { t: 'n', v: 4 });
    const snapshot = snapshotOf(model);
    // The user typed 99 over C4 in the grid, then the spill shrank to two cells.
    (snapshot.sheets[sheet.id]!.cellData as Record<number, Record<number, ICellData>>)[3]![2] = { v: 99, t: 2 };
    const source = worksheetShowing({
      '0,2': { f: '=SEQUENCE(A1)', v: 1, t: 2, isInArrayFormulaRange: true },
      '1,2': { v: 2, t: 2, isInArrayFormulaRange: true },
    });

    const cells = fromUniverWorkbook(snapshot, { previous: model, spillSources: new Map([[sheet.id, source]]) }).sheets[0]!
      .cells;

    expect(cells.get('C1')).toMatchObject({ D: true, F: 'C1:C2' });
    expect(cells.get('C2')).toEqual({ t: 'n', v: 2 });
    expect(cells.has('C3')).toBe(false);
    expect(cells.get('C4')).toMatchObject({ v: 99 });
  });

  it('hands the grid a spill with its flag and range, which is how it recognises one on load', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    setCell(sheet, 'C1', { t: 'n', v: 1, f: 'SEQUENCE(3)', F: 'C1:C3', D: true });
    const snapshot = snapshotOf(model);
    const anchor = (snapshot.sheets[sheet.id]!.cellData as Record<number, Record<number, ICellData>>)[0]![2]!;

    expect(anchor.fd).toBe(1);
    expect(anchor.ref).toBe('C1:C3');
  });

  it('does not extend a staggered spill into cells already claimed by a neighbouring spill', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    // Insert A2 before B1 on purpose so iteration order cannot mask the overlap.
    setCell(sheet, 'A2', { t: 'n', v: 10, f: 'SEQUENCE(2,1,10)' });
    setCell(sheet, 'B1', { t: 'n', v: 1, f: 'SEQUENCE(3)' });
    const source = worksheetShowing({
      '0,1': { f: '=SEQUENCE(3)', v: 1, t: 2, isInArrayFormulaRange: true },
      '1,1': { v: 2, t: 2, isInArrayFormulaRange: true },
      '2,1': { v: 3, t: 2, isInArrayFormulaRange: true },
      '1,0': { f: '=SEQUENCE(2,1,10)', v: 10, t: 2, isInArrayFormulaRange: true },
      '2,0': { v: 11, t: 2, isInArrayFormulaRange: true },
    });

    const cells = fromUniverWorkbook(snapshotOf(model), {
      previous: model,
      spillSources: new Map([[sheet.id, source]]),
    }).sheets[0]!.cells;

    expect(cells.get('B1')).toMatchObject({ D: true, F: 'B1:B3', v: 1 });
    expect(cells.get('A2')).toMatchObject({ D: true, F: 'A2:A3', v: 10 });
    expect(cells.get('B2')).toEqual({ t: 'n', v: 2 });
    expect(cells.get('A3')).toEqual({ t: 'n', v: 11 });
  });

  it('refreshes the anchor value and type from the live SpillSource', () => {
    const model = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = model.sheets[0]!;
    setCell(sheet, 'C1', { t: 'n', f: 'SEQUENCE(2)' });
    const source = worksheetShowing({
      '0,2': { f: '=SEQUENCE(2)', v: 42, t: 2, isInArrayFormulaRange: true },
      '1,2': { v: 43, t: 2, isInArrayFormulaRange: true },
    });

    const cells = fromUniverWorkbook(snapshotOf(model), {
      previous: model,
      spillSources: new Map([[sheet.id, source]]),
    }).sheets[0]!.cells;

    expect(cells.get('C1')).toMatchObject({ t: 'n', v: 42, D: true, F: 'C1:C2' });
    expect(cells.get('C2')).toEqual({ t: 'n', v: 43 });
  });
});
