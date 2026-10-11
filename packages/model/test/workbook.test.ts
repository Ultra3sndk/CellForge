import { describe, expect, it } from 'vitest';

import {
  addSheet,
  applyStyleToRange,
  assertValidSheetName,
  clearRange,
  cloneWorkbook,
  createEmptyWorkbook,
  createSheet,
  deleteCell,
  describeRange,
  getCell,
  getCellAt,
  getCellValue,
  getSheet,
  getUsedRange,
  indexOfSheet,
  isValidSheetName,
  moveSheet,
  parseRange,
  removeSheet,
  renameSheet,
  resolveStyle,
  setActiveSheet,
  setCell,
  setCellValue,
  setFormula,
  sheetByName,
  uniqueSheetName,
  writeRows,
  type CellRange,
} from '@cellforge/model';

describe('workbook structure', () => {
  it('creates a workbook with one sheet', () => {
    const workbook = createEmptyWorkbook();
    expect(workbook.sheets).toHaveLength(1);
    expect(workbook.sheets[0]!.name).toBe('Sheet1');
    expect(workbook.activeSheet).toBe(0);
    expect(workbook.dateSystem).toBe('1900');
  });

  it('accepts a localized first sheet name', () => {
    expect(createEmptyWorkbook({ firstSheetName: 'Feuille1' }).sheets[0]!.name).toBe('Feuille1');
  });

  it('validates sheet names', () => {
    expect(isValidSheetName('Feuil1')).toBe(true);
    expect(isValidSheetName('Q1 2026')).toBe(true);
    expect(isValidSheetName('')).toBe(false);
    expect(isValidSheetName('a'.repeat(32))).toBe(false);
    expect(isValidSheetName('a/b')).toBe(false);
    expect(isValidSheetName('a:b')).toBe(false);
    expect(isValidSheetName("'quoted'")).toBe(false);
    expect(() => assertValidSheetName('a[b]')).toThrow(/cannot contain/);
    expect(() => assertValidSheetName('a'.repeat(32))).toThrow(/31 characters/);
  });

  it('finds sheets by id and by name, ignoring case', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    expect(getSheet(workbook, sheet.id)).toBe(sheet);
    expect(sheetByName(workbook, 'sheet1')).toBe(sheet);
    expect(indexOfSheet(workbook, 'missing')).toBe(-1);
  });

  it('adds sheets with unique names', () => {
    const workbook = createEmptyWorkbook();
    expect(uniqueSheetName(workbook, 'Sheet1')).toBe('Sheet1 (2)');
    const added = addSheet(workbook, 'Sheet1');
    expect(added.name).toBe('Sheet1 (2)');
    const third = addSheet(workbook, 'Sheet1');
    expect(third.name).toBe('Sheet1 (3)');
  });

  it('truncates generated names to the Excel limit', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'x'.repeat(31) });
    const added = addSheet(workbook, 'x'.repeat(31));
    expect(added.name).toHaveLength(31);
    expect(added.name.endsWith(' (2)')).toBe(true);
  });

  it('rejects a rename that collides with another sheet', () => {
    const workbook = createEmptyWorkbook();
    const second = addSheet(workbook, 'Data');
    expect(() => renameSheet(workbook, second.id, 'sheet1')).toThrow(/already named/);
    renameSheet(workbook, second.id, 'Data 2026');
    expect(second.name).toBe('Data 2026');
  });

  it('keeps at least one sheet', () => {
    const workbook = createEmptyWorkbook();
    expect(() => removeSheet(workbook, workbook.sheets[0]!.id)).toThrow(/at least one worksheet/);
    const second = addSheet(workbook, 'Data');
    removeSheet(workbook, second.id);
    expect(workbook.sheets).toHaveLength(1);
  });

  it('moves sheets and clamps the target index', () => {
    const workbook = createEmptyWorkbook();
    const second = addSheet(workbook, 'Data');
    moveSheet(workbook, second.id, 0);
    expect(workbook.sheets[0]!.name).toBe('Data');
    moveSheet(workbook, second.id, 99);
    expect(workbook.sheets[1]!.name).toBe('Data');
  });

  it('activates a sheet by id', () => {
    const workbook = createEmptyWorkbook();
    const second = addSheet(workbook, 'Data');
    setActiveSheet(workbook, second.id);
    expect(workbook.activeSheet).toBe(1);
    expect(() => setActiveSheet(workbook, 'missing')).toThrow(/Unknown worksheet/);
  });
});

describe('cell writes', () => {
  it('infers a type from the value', () => {
    const sheet = createSheet('S');
    setCellValue(sheet, 'A1', 42);
    setCellValue(sheet, 'A2', 'text');
    setCellValue(sheet, 'A3', true);
    setCellValue(sheet, 'A4', '#DIV/0!');
    expect(getCell(sheet, 'A1')).toEqual({ t: 'n', v: 42 });
    expect(getCell(sheet, 'A2')).toEqual({ t: 's', v: 'text' });
    expect(getCell(sheet, 'A3')).toEqual({ t: 'b', v: true });
    expect(getCell(sheet, 'A4')).toEqual({ t: 'e', v: '#DIV/0!' });
  });

  it('clears a cell when the value is empty', () => {
    const sheet = createSheet('S');
    setCellValue(sheet, 'A1', 1);
    setCellValue(sheet, 'A1', null);
    expect(getCell(sheet, 'A1')).toBeUndefined();
    expect(getCellValue(sheet, 'A1')).toBeUndefined();
  });

  it('refuses values that cannot be written to a file', () => {
    const sheet = createSheet('S');
    expect(() => setCellValue(sheet, 'A1', new Date())).toThrow(/dateToSerial/);
    expect(() => setCellValue(sheet, 'A1', Number.NaN)).toThrow(/finite/);
    expect(() => setCellValue(sheet, 'A1', {})).toThrow(/Unsupported cell value/);
    expect(() => setCell(sheet, 'A1', { t: 'n', v: 'nope' })).toThrow(/needs a numeric value/);
    expect(() => setCell(sheet, 'A1', { t: 'e', v: 'boom' })).toThrow(/Excel error value/);
    expect(() => setCell(sheet, 'nope', { t: 'n', v: 1 })).toThrow(/Invalid cell address/);
  });

  it('reads cells by coordinate', () => {
    const sheet = createSheet('S');
    setCellValue(sheet, 'B7', 'here');
    expect(getCellAt(sheet, { row: 6, col: 1 })).toEqual({ t: 's', v: 'here' });
  });

  it('writes formulas without their leading equals sign', () => {
    const sheet = createSheet('S');
    setFormula(sheet, 'B1', '=SUM(A1:A3)');
    expect(getCell(sheet, 'B1')).toEqual({ t: 'n', f: 'SUM(A1:A3)' });
    setFormula(sheet, 'B1', 'A1*2');
    expect(getCell(sheet, 'B1')).toEqual({ t: 'n', f: 'A1*2' });
    expect(() => setFormula(sheet, 'B2', '=')).toThrow(/Empty formula/);
  });

  it('keeps formatting across a formula edit and drops the cached value', () => {
    const sheet = createSheet('S');
    setCell(sheet, 'B1', { t: 'n', v: 3, f: 'A1+1', z: '0.00', s: 4, w: '3.00' });
    setFormula(sheet, 'B1', 'A1+2');
    expect(getCell(sheet, 'B1')).toEqual({ t: 'n', f: 'A1+2', z: '0.00', s: 4 });
  });

  it('deletes cells and clears ranges', () => {
    const sheet = createSheet('S');
    setCellValue(sheet, 'A1', 1);
    setCellValue(sheet, 'B2', 2);
    deleteCell(sheet, 'A1');
    expect(getCell(sheet, 'A1')).toBeUndefined();
    const range = parseRange('A1:C3')!;
    clearRange(sheet, range);
    expect(getUsedRange(sheet)).toBeUndefined();
  });

  it('writes a block of values', () => {
    const sheet = createSheet('S');
    const written = writeRows(sheet, { row: 1, col: 1 }, [
      ['a', 1, true],
      ['b', 2, null],
    ]);
    expect(describeRange(sheet, written)).toBe('S!B2:D3');
    expect(getCellValue(sheet, 'B2')).toBe('a');
    expect(getCellValue(sheet, 'D3')).toBeUndefined();
    expect(() => writeRows(sheet, { row: 0, col: 0 }, [])).toThrow(/at least one row/);
  });
});

describe('used range', () => {
  it('is undefined on an empty sheet', () => {
    expect(getUsedRange(createSheet('S'))).toBeUndefined();
  });

  it('covers every used cell', () => {
    const sheet = createSheet('S');
    setCellValue(sheet, 'B2', 1);
    setCellValue(sheet, 'D5', 2);
    expect(getUsedRange(sheet)).toEqual({ start: { row: 1, col: 1 }, end: { row: 4, col: 3 } });
  });
});

describe('styles on cells', () => {
  it('applies one interned style to a whole range', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'total');
    const range = parseRange('A1:B2')!;
    const index = applyStyleToRange(workbook, sheet, range, { font: { bold: true } });

    expect(index).toBe(1);
    expect(getCell(sheet, 'A1')!.s).toBe(1);
    expect(getCell(sheet, 'B2')).toEqual({ t: 'z', s: 1 });
    expect(resolveStyle(workbook, index).font?.bold).toBe(true);
  });

  it('reuses the same record for an identical style', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    const first = applyStyleToRange(workbook, sheet, parseRange('A1')!, { font: { bold: true } });
    const second = applyStyleToRange(workbook, sheet, parseRange('B1')!, { font: { bold: true } });
    expect(first).toBe(second);
    expect(workbook.styles.cellXfs).toHaveLength(2);
  });

  it('removes styled-empty cells when the style is cleared', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    applyStyleToRange(workbook, sheet, parseRange('A1:B2')!, { fill: { pattern: 'solid' } });
    expect(sheet.cells.size).toBe(4);
    applyStyleToRange(workbook, sheet, parseRange('A1:B2')!, null);
    expect(sheet.cells.size).toBe(0);
  });

  it('keeps a value when its style is cleared', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 7);
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { font: { italic: true } });
    applyStyleToRange(workbook, sheet, parseRange('A1')!, null);
    expect(getCell(sheet, 'A1')).toEqual({ t: 'n', v: 7 });
  });
});

describe('cloning', () => {
  it('produces a structurally independent copy', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { font: { bold: true } });
    sheet.merges.push(parseRange('A1:B2')!);
    sheet.hiddenRows.add(3);
    const copy = cloneWorkbook(workbook);

    setCellValue(sheet, 'A1', 99);
    sheet.cells.delete('A1');
    sheet.hiddenRows.add(4);
    workbook.styles.cellXfs.push({ font: { italic: true } });

    expect(copy.sheets[0]!.cells.get('A1')).toEqual({ t: 'n', v: 1, s: 1 });
    expect(copy.sheets[0]!.hiddenRows.has(4)).toBe(false);
    expect(copy.styles.cellXfs).toHaveLength(2);
    expect(copy.sheets[0]!.merges).toHaveLength(1);
  });
});

describe('range description', () => {
  it('names the sheet and the range', () => {
    const sheet = createSheet('Q1 2026');
    const range: CellRange = { start: { row: 0, col: 0 }, end: { row: 1, col: 1 } };
    expect(describeRange(sheet, range)).toBe('Q1 2026!A1:B2');
  });
});
