import { describe, expect, it } from 'vitest';

import {
  addConditionalFormat,
  addPivot,
  addPivotCalculatedField,
  addSlicer,
  addThreadedComment,
  cloneWorkbook,
  createConditionalFormatRule,
  createEmptyWorkbook,
  createPivotDrillDownSheet,
  createPivotTable,
  createSlicer,
  createThreadedComment,
  evaluateConditionalFormats,
  evaluatePivotCalculatedFormula,
  extractPivotDrillDownRows,
  hashSheetPassword,
  iconSetCount,
  isCellLocked,
  moveSlicer,
  parseRange,
  protectSheet,
  refreshPivot,
  removePivotCalculatedField,
  removeSlicer,
  removeThreadedComment,
  replyToThreadedComment,
  setCellValue,
  setRangeLocked,
  setThreadedCommentResolved,
  threadedCommentsAt,
  unprotectSheet,
  updateSlicerSelection,
  verifySheetPassword,
  writeRows,
} from '../src/index.js';

describe('Palier 4 model features', () => {
  it('hashes and verifies sheet protection passwords and respects unlocked cells', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Securite' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'B1', 20);

    expect(hashSheetPassword('')).toBe('');
    expect(hashSheetPassword('secret')).toMatch(/^[0-9A-F]{4}$/);
    expect(isCellLocked(wb, sheet, 'A1')).toBe(false);

    protectSheet(sheet, { password: 'secret', allowSort: true, allowAutoFilter: true });
    expect(sheet.protection?.sheet).toBe(true);
    expect(verifySheetPassword(sheet.protection, 'secret')).toBe(true);
    expect(verifySheetPassword(sheet.protection, 'wrong')).toBe(false);
    expect(isCellLocked(wb, sheet, 'A1')).toBe(true);

    setRangeLocked(wb, sheet, parseRange('B1:B2')!, false);
    expect(isCellLocked(wb, sheet, 'A1')).toBe(true);
    expect(isCellLocked(wb, sheet, 'B1')).toBe(false);
    expect(isCellLocked(wb, sheet, 'B2')).toBe(false);

    expect(unprotectSheet(sheet, 'wrong')).toBe(false);
    expect(sheet.protection?.sheet).toBe(true);
    expect(unprotectSheet(sheet, 'secret')).toBe(true);
    expect(sheet.protection).toBeUndefined();
    expect(unprotectSheet(sheet)).toBe(true);
  });

  it('evaluates conditional formatting icon sets with normal and reversed ordering', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Icons' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 50);
    setCellValue(sheet, 'A3', 90);
    setCellValue(sheet, 'B1', 1);
    setCellValue(sheet, 'B2', 2);
    setCellValue(sheet, 'B3', 3);
    setCellValue(sheet, 'B4', 4);
    setCellValue(sheet, 'B5', 5);

    expect(iconSetCount('3TrafficLights1')).toBe(3);
    expect(iconSetCount('4Arrows')).toBe(4);
    expect(iconSetCount('5Rating')).toBe(5);

    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'A1:A3',
        kind: 'iconSet',
        iconSet: '3Arrows',
        iconReverse: true,
        iconShowValue: false,
      }),
    );
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B1:B5',
        kind: 'iconSet',
        iconSet: '5Rating',
      }),
    );

    const effects = evaluateConditionalFormats(sheet);
    expect(effects.get('A1')).toMatchObject({ iconSet: '3Arrows', iconIndex: 2, iconShowValue: false });
    expect(effects.get('A2')).toMatchObject({ iconSet: '3Arrows', iconIndex: 1, iconShowValue: false });
    expect(effects.get('A3')).toMatchObject({ iconSet: '3Arrows', iconIndex: 0, iconShowValue: false });
    expect(effects.get('B1')?.iconIndex).toBe(0);
    expect(effects.get('B5')?.iconIndex).toBe(4);
  });

  it('manages modern threaded comments with replies, resolve/reopen, and cloning', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Review' });
    const sheet = wb.sheets[0]!;
    const thread = addThreadedComment(
      sheet,
      createThreadedComment({
        cell: 'b2',
        author: 'Alice',
        text: 'Check Q3 revenue',
        timestamp: '2026-12-10T09:00:00Z',
      }),
    );
    expect(thread.cell).toBe('B2');
    const reply = replyToThreadedComment(sheet, thread.id, {
      author: 'Bob',
      text: 'Verified against invoice',
      timestamp: '2026-12-10T09:10:00Z',
    });
    expect(reply?.author).toBe('Bob');
    expect(setThreadedCommentResolved(sheet, thread.id, true)).toBe(true);
    expect(threadedCommentsAt(sheet, 'B2')[0]?.resolved).toBe(true);

    const copy = cloneWorkbook(wb);
    setThreadedCommentResolved(copy.sheets[0]!, thread.id, false);
    expect(copy.sheets[0]!.threadedComments?.[0]?.resolved).toBeUndefined();
    expect(sheet.threadedComments?.[0]?.resolved).toBe(true);

    expect(removeThreadedComment(sheet, thread.id)).toBe(true);
    expect(sheet.threadedComments).toBeUndefined();
    expect(removeThreadedComment(sheet, 'missing')).toBe(false);
    expect(() => createThreadedComment({ cell: 'INVALID', author: 'A', text: 'x' })).toThrow();
    expect(() => createThreadedComment({ cell: 'A1', author: '', text: 'x' })).toThrow();
  });

  it('evaluates pivot calculated fields, slicers, and drill-down sheets', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sales' });
    const sheet = wb.sheets[0]!;
    writeRows(sheet, { row: 0, col: 0 }, [
      ['Region', 'Revenue', 'Cost'],
      ['North', 100, 60],
      ['North', 200, 120],
      ['South', 150, 90],
    ]);

    expect(evaluatePivotCalculatedFormula('([Revenue] - [Cost]) / [Revenue]', new Map([['Revenue', 200], ['Cost', 50]]))).toBeCloseTo(0.75);
    expect(evaluatePivotCalculatedFormula('-[Cost] + +10 * 2', new Map([['Cost', 5]]))).toBe(15);
    expect(evaluatePivotCalculatedFormula('[Revenue] / 0', new Map([['Revenue', 10]]))).toBeUndefined();
    expect(evaluatePivotCalculatedFormula('=bad + (1', new Map())).toBeUndefined();

    const pivot = createPivotTable(wb, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      dataFields: [{ name: 'Revenue', aggregation: 'sum' }],
      location: 'E1',
    });
    addPivotCalculatedField(pivot, { name: 'Margin', formula: '([Revenue] - [Cost]) / [Revenue]' });
    addPivot(sheet, pivot);
    refreshPivot(wb, sheet, pivot);

    // North: Revenue = 300, Cost = 180 => Margin = 0.4
    expect(sheet.cells.get('E2')?.v).toBe('North');
    expect(sheet.cells.get('F2')?.v).toBe(300);
    expect(sheet.cells.get('G2')?.v).toBeCloseTo(0.4);
    // Grand total: Revenue = 450, Cost = 270 => Margin = 0.4
    expect(sheet.cells.get('F4')?.v).toBe(450);
    expect(sheet.cells.get('G4')?.v).toBeCloseTo(0.4);

    // Slicer filters pivot to South only.
    const slicer = addSlicer(
      sheet,
      createSlicer(wb, sheet, { pivotId: pivot.id, field: 'Region', name: 'Regions', columns: 2 }),
    );
    expect(updateSlicerSelection(wb, sheet, slicer.id, ['South'])).toBe(true);
    expect(sheet.cells.get('E2')?.v).toBe('South');
    expect(sheet.cells.get('F2')?.v).toBe(150);
    expect(moveSlicer(sheet, slicer.id, { col: 10, row: 3 })).toBe(true);

    // Drill-down respects active slicer filter.
    const extracted = extractPivotDrillDownRows(wb, sheet, pivot);
    expect(extracted.headers).toEqual(['Region', 'Revenue', 'Cost']);
    expect(extracted.rows).toHaveLength(1);
    expect(extracted.rows[0]?.[0]).toBe('South');

    const detailSheet = createPivotDrillDownSheet(wb, sheet, pivot);
    expect(wb.sheets.length).toBe(2);
    expect(detailSheet.cells.get('A1')?.v).toBe('Region');
    expect(detailSheet.cells.get('A2')?.v).toBe('South');
    expect(detailSheet.cells.get('B2')?.v).toBe(150);
    expect(detailSheet.panes.frozenRows).toBe(1);

    expect(removeSlicer(wb, sheet, slicer.id)).toBe(true);
    expect(sheet.slicers).toBeUndefined();
    expect(sheet.cells.get('F4')?.v).toBe(450);

    expect(removePivotCalculatedField(pivot, 'Margin')).toBe(true);
    expect(pivot.calculatedFields).toBeUndefined();
  });
});
