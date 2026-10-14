/**
 * Pivot helpers: create from a range, refresh layout, aggregate.
 */

import { describe, expect, it } from 'vitest';

import {
  aggregatePivotValues,
  createEmptyWorkbook,
  createPivotTable,
  refreshPivot,
  setCellValue,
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

  it('recomputes after a source edit', () => {
    const { workbook, sheet } = sampleWorkbook();
    const pivot = createPivotTable(workbook, sheet, {
      sourceRange: 'A1:C4',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'E1',
    });
    refreshPivot(workbook, sheet, pivot);
    setCellValue(sheet, 'C2', 100);
    refreshPivot(workbook, sheet, pivot);
    // East total becomes 100 + 20 = 120 (no column fields → single value column).
    expect(sheet.cells.get('E2')?.v).toBe('East');
    expect(sheet.cells.get('F2')?.v).toBe(120);
  });
});

describe('aggregatePivotValues', () => {
  it('supports the common aggregations', () => {
    expect(aggregatePivotValues([1, 2, 3], 'sum')).toBe(6);
    expect(aggregatePivotValues([1, 2, 3], 'average')).toBe(2);
    expect(aggregatePivotValues([1, 2, 3], 'count')).toBe(3);
    expect(aggregatePivotValues([1, 2, 3], 'max')).toBe(3);
    expect(aggregatePivotValues([1, 2, 3], 'min')).toBe(1);
    expect(aggregatePivotValues([2, 4], 'product')).toBe(8);
  });
});
