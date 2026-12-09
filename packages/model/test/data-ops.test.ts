import { describe, expect, it } from 'vitest';
import {
  applySheetFilter,
  clearSheetFilter,
  createEmptyWorkbook,
  deleteDefinedName,
  freezeFirstColumn,
  freezePanesAt,
  freezeTopRow,
  getDistinctColumnValues,
  internStyle,
  isAllowedHyperlinkTarget,
  isValidDefinedName,
  listDefinedNames,
  listSheetHyperlinks,
  parseRange,
  pasteSpecialRange,
  removeCellHyperlink,
  removeDuplicateRows,
  setCellHyperlink,
  setCellValue,
  setFormula,
  sortSheetRange,
  textToColumns,
  unfreezePanes,
  upsertDefinedName,
} from '../src/index.js';

describe('Palier 1 data operations', () => {
  it('sorts a range by multiple keys while keeping headers fixed and blanks at the bottom', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Amount');
    setCellValue(sheet, 'A2', 'Sud');
    setCellValue(sheet, 'B2', 30);
    setCellValue(sheet, 'A3', 'Nord');
    setCellValue(sheet, 'B3', 10);
    setCellValue(sheet, 'A4', 'Nord');
    setCellValue(sheet, 'B4', 50);
    setCellValue(sheet, 'B5', 99); // blank A5

    const boldStyle = internStyle(wb.styles, { font: { bold: true } });
    sheet.cells.get('A4')!.s = boldStyle;

    sortSheetRange(sheet, parseRange('A1:B5')!, {
      hasHeader: true,
      keys: [
        { column: 0, direction: 'asc' },
        { column: 1, direction: 'desc' },
      ],
    });

    expect(sheet.cells.get('A1')?.v).toBe('Region');
    expect(sheet.cells.get('A2')?.v).toBe('Nord');
    expect(sheet.cells.get('B2')?.v).toBe(50);
    expect(sheet.cells.get('A2')?.s).toBe(boldStyle);
    expect(sheet.cells.get('A3')?.v).toBe('Nord');
    expect(sheet.cells.get('B3')?.v).toBe(10);
    expect(sheet.cells.get('A4')?.v).toBe('Sud');
    expect(sheet.cells.get('B4')?.v).toBe(30);
    expect(sheet.cells.get('A5')).toBeUndefined();
    expect(sheet.cells.get('B5')?.v).toBe(99);
  });

  it('filters rows, lists distinct values, and clears filter cleanly', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sales' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'City');
    setCellValue(sheet, 'B1', 'Total');
    setCellValue(sheet, 'A2', 'Paris');
    setCellValue(sheet, 'B2', 100);
    setCellValue(sheet, 'A3', 'Lyon');
    setCellValue(sheet, 'B3', 250);
    setCellValue(sheet, 'A4', 'Paris');
    setCellValue(sheet, 'B4', 400);

    const range = parseRange('A1:B4')!;
    expect(getDistinctColumnValues(sheet, range, 0)).toEqual(['Lyon', 'Paris']);

    const outcome = applySheetFilter(sheet, range, [
      { column: 0, predicate: { kind: 'values', allowed: ['Paris'] } },
      { column: 1, predicate: { kind: 'gte', value: 200 } },
    ]);
    expect(outcome).toEqual({ visibleRows: 1, hiddenRows: 2 });
    expect(sheet.hiddenRows.has(1)).toBe(true);
    expect(sheet.hiddenRows.has(2)).toBe(true);
    expect(sheet.hiddenRows.has(3)).toBe(false);
    expect(sheet.autoFilter).toEqual(range);

    const unhidden = clearSheetFilter(sheet, true);
    expect(unhidden).toBe(2);
    expect(sheet.hiddenRows.size).toBe(0);
    expect(sheet.autoFilter).toBeUndefined();
  });

  it('removes duplicate rows and compacts remaining rows upward', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'List' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Code');
    setCellValue(sheet, 'B1', 'Label');
    setCellValue(sheet, 'A2', 'X1');
    setCellValue(sheet, 'B2', 'Alpha');
    setCellValue(sheet, 'A3', 'x1');
    setCellValue(sheet, 'B3', 'Beta');
    setCellValue(sheet, 'A4', 'X2');
    setCellValue(sheet, 'B4', 'Gamma');

    const res = removeDuplicateRows(sheet, parseRange('A1:B4')!, {
      hasHeader: true,
      columns: [0],
    });
    expect(res).toEqual({ removedCount: 1, keptCount: 2 });
    expect(sheet.cells.get('A2')?.v).toBe('X1');
    expect(sheet.cells.get('B2')?.v).toBe('Alpha');
    expect(sheet.cells.get('A3')?.v).toBe('X2');
    expect(sheet.cells.get('B3')?.v).toBe('Gamma');
    expect(sheet.cells.get('A4')).toBeUndefined();
  });

  it('splits text to columns with type coercion and consecutive delimiter collapsing', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Import' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Paris; 42; true');
    setCellValue(sheet, 'A2', 'Lyon;; 15.5');

    const res = textToColumns(sheet, parseRange('A1:A2')!, {
      delimiter: ';',
      treatConsecutiveAsOne: true,
      parseTypes: true,
    });
    expect(res).toEqual({ splitRows: 2, maxColumns: 3 });
    expect(sheet.cells.get('A1')?.v).toBe('Paris');
    expect(sheet.cells.get('B1')?.v).toBe(42);
    expect(sheet.cells.get('B1')?.t).toBe('n');
    expect(sheet.cells.get('C1')?.v).toBe(true);
    expect(sheet.cells.get('C1')?.t).toBe('b');
    expect(sheet.cells.get('A2')?.v).toBe('Lyon');
    expect(sheet.cells.get('B2')?.v).toBe(15.5);
  });

  it('supports all Paste Special modes including values, formats, transpose, and arithmetic', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Calc' });
    const sheet = wb.sheets[0]!;
    const accent = internStyle(wb.styles, { font: { bold: true } });
    setFormula(sheet, 'A1', '10+5');
    sheet.cells.get('A1')!.v = 15;
    sheet.cells.get('A1')!.s = accent;
    setCellValue(sheet, 'B1', 0);

    // Values only
    pasteSpecialRange(wb, sheet, parseRange('A1:B1')!, sheet, 'A3', 'values');
    expect(sheet.cells.get('A3')?.v).toBe(15);
    expect(sheet.cells.get('A3')?.f).toBeUndefined();
    expect(sheet.cells.get('A3')?.s).toBeUndefined();

    // Formats only
    setCellValue(sheet, 'A4', 99);
    pasteSpecialRange(wb, sheet, parseRange('A1:A1')!, sheet, 'A4', 'formats');
    expect(sheet.cells.get('A4')?.v).toBe(99);
    expect(sheet.cells.get('A4')?.s).toBeDefined();

    // Transpose
    pasteSpecialRange(wb, sheet, parseRange('A1:B1')!, sheet, 'D1', 'transpose');
    expect(sheet.cells.get('D1')?.v).toBe(15);
    expect(sheet.cells.get('D2')?.v).toBe(0);

    // Arithmetic add & divide-by-zero
    setCellValue(sheet, 'E1', 5);
    setCellValue(sheet, 'F1', 10);
    pasteSpecialRange(wb, sheet, parseRange('A1:B1')!, sheet, 'E1', 'add');
    expect(sheet.cells.get('E1')?.v).toBe(20);
    pasteSpecialRange(wb, sheet, parseRange('A1:B1')!, sheet, 'E1', 'divide');
    expect(sheet.cells.get('F1')?.t).toBe('e');
    expect(sheet.cells.get('F1')?.v).toBe('#DIV/0!');
  });

  it('manages freeze panes, defined names, and hyperlinks with strict validation', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Main' });
    const sheet = wb.sheets[0]!;

    expect(freezePanesAt(sheet, 'C4')).toEqual({ frozenRows: 3, frozenCols: 2 });
    expect(freezeTopRow(sheet)).toEqual({ frozenRows: 1, frozenCols: 0 });
    expect(freezeFirstColumn(sheet)).toEqual({ frozenRows: 0, frozenCols: 1 });
    unfreezePanes(sheet);
    expect(sheet.panes).toEqual({ frozenRows: 0, frozenCols: 0 });

    expect(isValidDefinedName('TaxRate_2026')).toBe(true);
    expect(isValidDefinedName('A1')).toBe(false);
    expect(isValidDefinedName('123Bad')).toBe(false);

    upsertDefinedName(wb, { name: 'TaxRate', refersTo: '=Main!$B$1' });
    upsertDefinedName(wb, { name: 'taxrate', refersTo: 'Main!$B$2' });
    expect(listDefinedNames(wb)).toHaveLength(1);
    expect(listDefinedNames(wb)[0]?.refersTo).toBe('Main!$B$2');
    expect(deleteDefinedName(wb, 'TaxRate')).toBe(true);
    expect(listDefinedNames(wb)).toHaveLength(0);

    expect(isAllowedHyperlinkTarget('https://example.com')).toBe(true);
    expect(isAllowedHyperlinkTarget('#Main!B2')).toBe(true);
    expect(isAllowedHyperlinkTarget('javascript:alert(1)')).toBe(false);

    setCellHyperlink(sheet, 'B2', { target: 'https://example.com', tooltip: 'Docs' }, 'Open Docs');
    expect(listSheetHyperlinks(sheet)).toEqual([
      { ref: 'B2', link: { target: 'https://example.com', tooltip: 'Docs' }, text: 'Open Docs' },
    ]);
    expect(removeCellHyperlink(sheet, 'B2')).toBe(true);
    expect(sheet.cells.get('B2')?.v).toBe('Open Docs');
    expect(sheet.cells.get('B2')?.l).toBeUndefined();
  });
});
