import { describe, expect, it } from 'vitest';
import {
  addPivot,
  addSparkline,
  createEmptyWorkbook,
  createPivotTable,
  createSparkline,
  partsToSerial,
  pivotDistinctFieldValues,
  refreshPivot,
  removeSparkline,
  resolveSparklineValues,
  setCellValue,
} from '../src/index.js';

describe('Palier 2 sparklines and pivot enhancements', () => {
  it('creates, resolves, replaces, and removes sparklines', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'KPI' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A2', 10);
    setCellValue(sheet, 'B2', -5);
    setCellValue(sheet, 'C2', 25);
    setCellValue(sheet, 'D2', 40);

    const spk = createSparkline({
      cell: 'E2',
      dataRange: 'A2:D2',
      type: 'column',
      color: '#0B6E4F',
      negativeColor: '#D14343',
      highPointColor: '#1E88E5',
    });
    addSparkline(sheet, spk);
    expect(sheet.sparklines).toHaveLength(1);
    expect(resolveSparklineValues(wb, sheet, spk)).toEqual([10, -5, 25, 40]);

    // Adding a second sparkline on the same cell replaces the previous one
    addSparkline(
      sheet,
      createSparkline({ cell: 'E2', dataRange: 'A2:D2', type: 'line', showMarkers: true }),
    );
    expect(sheet.sparklines).toHaveLength(1);
    expect(sheet.sparklines?.[0]?.type).toBe('line');

    expect(removeSparkline(sheet, 'E2')).toBe(true);
    expect(sheet.sparklines).toBeUndefined();
  });

  it('filters pivot tables by pageFilterValues and groups rows by numeric step and date year/month', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sales' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Date');
    setCellValue(sheet, 'C1', 'Score');
    setCellValue(sheet, 'D1', 'Revenue');

    const rows: [string, number, number, number][] = [
      ['Nord', partsToSerial({ year: 2025, month: 1, day: 15 }, '1900'), 12, 100],
      ['Nord', partsToSerial({ year: 2025, month: 2, day: 20 }, '1900'), 18, 200],
      ['Sud', partsToSerial({ year: 2026, month: 1, day: 10 }, '1900'), 25, 300],
      ['Sud', partsToSerial({ year: 2026, month: 2, day: 5 }, '1900'), 29, 400],
    ];
    rows.forEach(([region, serial, score, rev], idx) => {
      const r = idx + 2;
      setCellValue(sheet, `A${r}`, region);
      setCellValue(sheet, `B${r}`, serial);
      setCellValue(sheet, `C${r}`, score);
      setCellValue(sheet, `D${r}`, rev);
    });

    const pivot = createPivotTable(wb, sheet, {
      sourceRange: 'A1:D5',
      rowFields: ['Score'],
      pageFields: ['Region'],
      dataFields: [{ name: 'Revenue', aggregation: 'sum' }],
      location: 'F1',
    });
    addPivot(sheet, pivot);

    expect(pivotDistinctFieldValues(wb, sheet, pivot, 'Region')).toEqual(['Nord', 'Sud']);

    // Page filter: Nord only + numeric grouping by step 10 -> single bucket "10-20" summing 300
    pivot.pageFilterValues = { Region: ['Nord'] };
    pivot.rowGrouping = { field: 'Score', kind: 'numberStep', step: 10 };
    refreshPivot(wb, sheet, pivot);
    expect(sheet.cells.get('F2')?.v).toBe('10-20');
    expect(sheet.cells.get('G2')?.v).toBe(300);

    // Date grouping by year across all regions
    delete pivot.pageFilterValues;
    pivot.rowFields = ['Date'];
    pivot.rowGrouping = { field: 'Date', kind: 'year' };
    refreshPivot(wb, sheet, pivot);
    expect(sheet.cells.get('F2')?.v).toBe('2025');
    expect(sheet.cells.get('G2')?.v).toBe(300);
    expect(sheet.cells.get('F3')?.v).toBe('2026');
    expect(sheet.cells.get('G3')?.v).toBe(700);
  });
});
