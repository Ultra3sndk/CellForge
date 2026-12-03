/**
 * Pivot helpers: create from a range, refresh layout, aggregate.
 */

import { describe, expect, it } from 'vitest';

import {
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  addPivot,
  addSheet,
  aggregatePivotValues,
  cloneWorkbook,
  createEmptyWorkbook,
  createPivotTable,
  nextPivotCacheId,
  pivotFieldNames,
  refreshPivot,
  resolvePivotSourceSheet,
  setCellValue,
  toCellKey,
} from '../src/index.js';

function sampleWorkbook() {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Region');
  setCellValue(sheet, 'B1', 'Product');
  setCellValue(sheet, 'C1', 'Sales');
  setCellValue(sheet, 'A2', 'East');
  setCellValue(sheet, 'B2', 'A');
  setCellValue(sheet, 'C2', 10);
  setCellValue(sheet, 'A3', 'East');
  setCellValue(sheet, 'B3', 'B');
  setCellValue(sheet, 'C3', 20);
  setCellValue(sheet, 'A4', 'West');
  setCellValue(sheet, 'B4', 'A');
  setCellValue(sheet, 'C4', 30);
  return { workbook, sheet };
}

describe('createPivotTable', () => {
  it('builds fields from a source range', () => {
    const { workbook, sheet } = sampleWorkbook();
    const pivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      colFields: ['Product'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'E1',
    });
    expect(pivot.editable).toBe(true);
    expect(pivot.rowFields).toEqual(['Region']);
    expect(pivot.colFields).toEqual(['Product']);
    expect(pivot.dataFields[0]?.aggregation).toBe('sum');
    expect(pivot.cacheId).toBeGreaterThan(0);
  });

  it('rejects unknown field names', () => {
    const { workbook, sheet } = sampleWorkbook();
    expect(() =>
      createPivotTable(workbook, sheet, {
        sourceRange: 'A1:C4',
        rowFields: ['Missing'],
      }),
    ).toThrow(/Unknown pivot field/);
  });

  it('copies input arrays, deduplicates headers, validates location, clamps default column, and scopes cacheId per workbook', () => {
    const { workbook, sheet } = sampleWorkbook();
    const rowFields = ['Region'];
    const colFields = ['Product'];
    const pageFields: string[] = [];
    const first = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields,
      colFields,
      pageFields,
      location: '$e$1',
    });
    rowFields.push('Product');
    colFields.pop();
    pageFields.push('Sales');
    expect(first.rowFields).toEqual(['Region']);
    expect(first.colFields).toEqual(['Product']);
    expect(first.pageFields).toEqual([]);
    expect(first.location).toBe('E1');
    addPivot(sheet, first);

    const otherSheet = addSheet(workbook, 'Other');
    setCellValue(otherSheet, 'A1', 'Amount');
    setCellValue(otherSheet, 'B1', 'Amount');
    setCellValue(otherSheet, 'A2', 1);
    setCellValue(otherSheet, 'B2', 2);
    expect(pivotFieldNames(otherSheet, { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } })).toEqual([
      'Amount',
      'Amount2',
    ]);
    const second = createPivotTable(workbook, otherSheet, {
      sourceRange: 'A1:B2',
      rowFields: ['Amount'],
      dataFields: ['Amount2'],
      name: first.name,
    });
    expect(second.name).not.toBe(first.name);
    expect(second.cacheId).toBe(first.cacheId + 1);

    // A fresh workbook starts its own cacheId sequence rather than leaking global state.
    const independent = createEmptyWorkbook();
    expect(nextPivotCacheId(independent)).toBe(1);

    // Invalid location is rejected; source at the right edge clamps default location to XFD.
    expect(() =>
      createPivotTable(workbook, sheet, { sourceRange: 'A1:C4', location: 'not-a-cell' }),
    ).toThrow(/Invalid pivot location/);

    const edge = createEmptyWorkbook({ firstSheetName: 'Edge' });
    const edgeSheet = edge.sheets[0]!;
    setCellValue(edgeSheet, toCellKey({ row: 0, col: MAX_COLUMN_INDEX - 1 }), 'K');
    setCellValue(edgeSheet, toCellKey({ row: 0, col: MAX_COLUMN_INDEX }), 'V');
    setCellValue(edgeSheet, toCellKey({ row: 1, col: MAX_COLUMN_INDEX - 1 }), 'a');
    setCellValue(edgeSheet, toCellKey({ row: 1, col: MAX_COLUMN_INDEX }), 5);
    const edgePivot = createPivotTable(edge, edgeSheet, {
      sourceRange: { start: { row: 0, col: MAX_COLUMN_INDEX - 1 }, end: { row: 1, col: MAX_COLUMN_INDEX } },
      rowFields: ['K'],
      dataFields: ['V'],
    });
    expect(edgePivot.location).toBe('XFD1');
  });
});

describe('refreshPivot', () => {
  it('writes a cross-tabulation into the layout cells', () => {
    const { workbook, sheet } = sampleWorkbook();
    const pivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      colFields: ['Product'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'E1',
    });
    const range = refreshPivot(workbook, sheet, pivot);
    expect(range).toBeDefined();
    // Layout: E1=Region, F1=A, G1=B; E2=East with 10 and 20; E3=West with 30.
    expect(sheet.cells.get('E1')?.v).toBe('Region');
    expect(sheet.cells.get('F1')?.v).toBe('A');
    expect(sheet.cells.get('G1')?.v).toBe('B');
    expect(sheet.cells.get('E2')?.v).toBe('East');
    expect(sheet.cells.get('F2')?.v).toBe(10);
    expect(sheet.cells.get('G2')?.v).toBe(20);
    expect(sheet.cells.get('E3')?.v).toBe('West');
    expect(sheet.cells.get('F3')?.v).toBe(30);
  });

  it('recomputes after a source edit without duplicating Grand Total or wiping adjacent cells', () => {
    const { workbook, sheet } = sampleWorkbook();
    setCellValue(sheet, 'G1', 'user-right');
    setCellValue(sheet, 'E5', 'user-below');
    const pivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'E1',
    });
    refreshPivot(workbook, sheet, pivot);
    expect(sheet.cells.get('G1')?.v).toBe('user-right');
    expect(sheet.cells.get('E5')?.v).toBe('user-below');
    expect(sheet.cells.get('E4')?.v).toBe('Grand Total');
    expect(sheet.cells.get('F4')?.v).toBe(60);

    setCellValue(sheet, 'C2', 100);
    refreshPivot(workbook, sheet, pivot);
    expect(sheet.cells.get('E2')?.v).toBe('East');
    expect(sheet.cells.get('F2')?.v).toBe(120);
    expect(sheet.cells.get('G1')?.v).toBe('user-right');
    expect(sheet.cells.get('E5')?.v).toBe('user-below');

    // Shrinking the pivot clears the old row 4 completely (also after cloning the workbook).
    const clone = cloneWorkbook(workbook);
    const clonedSheet = clone.sheets[0]!;
    setCellValue(clonedSheet, 'A4', 'East');
    refreshPivot(clone, clonedSheet, pivot);
    expect(clonedSheet.cells.get('E3')?.v).toBe('Grand Total');
    expect(clonedSheet.cells.has('E4')).toBe(false);
    expect(clonedSheet.cells.get('E5')?.v).toBe('user-below');
  });

  it('aligns headers with multiple data fields when colFields is empty and stays inside sheet bounds', () => {
    const { workbook, sheet } = sampleWorkbook();
    const pivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      colFields: [],
      dataFields: [
        { name: 'Sales', aggregation: 'sum' },
        { name: 'Sales', aggregation: 'count' },
      ],
      location: 'E1',
    });
    refreshPivot(workbook, sheet, pivot);
    expect(sheet.cells.get('E1')?.v).toBe('Region');
    expect(sheet.cells.get('F1')?.v).toBe('Sum of Sales');
    expect(sheet.cells.get('G1')?.v).toBe('Count of Sales');
    expect(sheet.cells.has('H1')).toBe(false);
    expect(sheet.cells.get('E2')?.v).toBe('East');
    expect(sheet.cells.get('F2')?.v).toBe(30);
    expect(sheet.cells.get('G2')?.v).toBe(2);

    // Near bottom-right corner does not throw RangeError.
    const cornerPivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: toCellKey({ row: MAX_ROW_INDEX - 1, col: MAX_COLUMN_INDEX }),
    });
    const clamped = refreshPivot(workbook, sheet, cornerPivot);
    expect(clamped?.end.row).toBe(MAX_ROW_INDEX);
    expect(clamped?.end.col).toBe(MAX_COLUMN_INDEX);
  });

  it('resolves source sheets case-insensitively and returns undefined when missing', () => {
    const { workbook, sheet } = sampleWorkbook();
    const other = addSheet(workbook, 'Layout');
    const pivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      dataFields: ['Sales'],
    });
    pivot.sourceRef = 'data!$A$1:$C$4';
    expect(resolvePivotSourceSheet(workbook, pivot, other)).toBe(sheet);

    pivot.sourceRef = 'Missing!$A$1:$C$4';
    expect(resolvePivotSourceSheet(workbook, pivot, other)).toBeUndefined();
    expect(refreshPivot(workbook, other, pivot)).toBeUndefined();

    pivot.sourceRef = '$A$1:$C$4';
    expect(resolvePivotSourceSheet(workbook, pivot, other)).toBe(other);
  });
});

describe('aggregatePivotValues', () => {
  it('supports the common aggregations, ignores nulls in count, and handles large arrays without stack overflow', () => {
    expect(aggregatePivotValues([1, 2, 3], 'sum')).toBe(6);
    expect(aggregatePivotValues([1, 2, 3], 'average')).toBe(2);
    expect(aggregatePivotValues([1, 2, 3], 'count')).toBe(3);
    expect(aggregatePivotValues([1, null, undefined, 'x'], 'count')).toBe(2);
    expect(aggregatePivotValues([null, undefined], 'count')).toBeUndefined();
    expect(aggregatePivotValues([], 'count')).toBeUndefined();
    expect(aggregatePivotValues([1, 2, 3], 'max')).toBe(3);
    expect(aggregatePivotValues([1, 2, 3], 'min')).toBe(1);
    expect(aggregatePivotValues([2, 4], 'product')).toBe(8);

    const many = Array.from({ length: 200_000 }, (_, i) => i - 50_000);
    expect(aggregatePivotValues(many, 'min')).toBe(-50_000);
    expect(aggregatePivotValues(many, 'max')).toBe(149_999);
  });
});
