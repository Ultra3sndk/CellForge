import { describe, expect, it } from 'vitest';

import {
  addChart,
  addPivot,
  addQuery,
  addSheet,
  applyStyleToRange,
  assertValidSheetName,
  clearRange,
  cloneWorkbook,
  createChart,
  createEmptyWorkbook,
  createPivotTable,
  createQuery,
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
    expect(() => assertValidSheetName('a:b')).toThrow(/or :/);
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

  it('truncates generated names to the Excel limit and strips leading/trailing apostrophes', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'x'.repeat(31) });
    const added = addSheet(workbook, 'x'.repeat(31));
    expect(added.name).toHaveLength(31);
    expect(added.name.endsWith(' (2)')).toBe(true);
    expect(uniqueSheetName(workbook, 'y'.repeat(40))).toBe('y'.repeat(31));
    expect(uniqueSheetName(workbook, `${'z'.repeat(30)}'tail`)).toBe('z'.repeat(30));
    expect(uniqueSheetName(workbook, "'quoted'")).toBe('quoted');
    expect(isValidSheetName(uniqueSheetName(workbook, "'''"))).toBe(true);
  });

  it('rejects a rename that collides with another sheet and updates dependent references', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const data = workbook.sheets[0]!;
    setCellValue(data, 'A1', 'Cat');
    setCellValue(data, 'B1', 'Sales');
    setCellValue(data, 'A2', 'East');
    setCellValue(data, 'B2', 10);
    setCellValue(data, 'A3', 'West');
    setCellValue(data, 'B3', 20);

    const second = addSheet(workbook, 'Summary');
    expect(() => renameSheet(workbook, second.id, 'data')).toThrow(/already named/);

    workbook.definedNames.push({ name: 'SalesTotal', refersTo: 'SUM(Data!$B$2:$B$3)' });
    setFormula(second, 'A1', 'Data!B2+"Data!B2"+[1]Data!B2');
    setCell(second, 'A2', { t: 's', v: 'link', l: { target: '#Data!A1' } });
    const chart = createChart(data, { type: 'col', dataRange: 'A1:B3' });
    chart.series[0]!.title = 'Data!$B$1';
    addChart(second, chart);
    const pivot = createPivotTable(workbook, data, { sourceRange: 'A1:B3', rowFields: ['Cat'], dataFields: ['Sales'] });
    addPivot(second, pivot);
    const query = addQuery(
      workbook,
      createQuery({ name: 'ImportData', source: { kind: 'file', location: 'a.csv', format: 'csv' }, load: { sheet: 'Data' } }),
    );
    query.loaded = { sheet: 'Data', range: 'A1:B3' };

    renameSheet(workbook, data.id, 'Q1 2026');
    expect(data.name).toBe('Q1 2026');
    expect(workbook.definedNames[0]!.refersTo).toBe("SUM('Q1 2026'!$B$2:$B$3)");
    expect(getCell(second, 'A1')!.f).toBe(`'Q1 2026'!B2+"Data!B2"+[1]Data!B2`);
    expect(getCell(second, 'A2')!.l?.target).toBe("#'Q1 2026'!A1");
    expect(chart.series[0]!.values).toBe("'Q1 2026'!$B$2:$B$3");
    expect(chart.series[0]!.categories).toBe("'Q1 2026'!$A$2:$A$3");
    expect(chart.series[0]!.title).toBe("'Q1 2026'!$B$1");
    expect(pivot.sourceRef).toBe("'Q1 2026'!$A$1:$B$3");
    expect(query.load.sheet).toBe('Q1 2026');
    expect(query.loaded?.sheet).toBe('Q1 2026');
  });

  it('keeps at least one visible sheet, updates activeSheet, and drops sheet-scoped defined names', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'First' });
    const first = workbook.sheets[0]!;
    expect(() => removeSheet(workbook, first.id)).toThrow(/at least one worksheet/);

    const hidden = createSheet('Hidden', { visibility: 'hidden' });
    workbook.sheets.push(hidden);
    expect(() => removeSheet(workbook, first.id)).toThrow(/at least one visible worksheet/);

    const third = addSheet(workbook, 'Third');
    workbook.definedNames.push(
      { name: 'LocalName', refersTo: 'First!$A$1', sheetId: first.id },
      { name: 'GlobalName', refersTo: 'Third!$A$1' },
    );
    setActiveSheet(workbook, third.id);
    expect(workbook.activeSheet).toBe(2);

    removeSheet(workbook, first.id);
    // Active sheet index shifts down to stay on 'Third', and First's scoped name is removed.
    expect(workbook.activeSheet).toBe(1);
    expect(workbook.sheets[workbook.activeSheet]!.id).toBe(third.id);
    expect(workbook.definedNames).toEqual([{ name: 'GlobalName', refersTo: 'Third!$A$1' }]);

    // Removing the active sheet when the fallback slot is hidden switches to a visible sheet.
    const fourth = addSheet(workbook, 'Fourth');
    setActiveSheet(workbook, third.id);
    removeSheet(workbook, third.id);
    expect(workbook.sheets[workbook.activeSheet]!.id).toBe(fourth.id);
    expect(workbook.sheets[workbook.activeSheet]!.visibility).toBe('visible');
  });

  it('moves sheets, rejects non-finite indexes, and tracks activeSheet', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'A' });
    const a = workbook.sheets[0]!;
    const b = addSheet(workbook, 'B');
    const c = addSheet(workbook, 'C');
    setActiveSheet(workbook, b.id);
    expect(workbook.activeSheet).toBe(1);

    moveSheet(workbook, c.id, 0);
    expect(workbook.sheets.map((s) => s.name)).toEqual(['C', 'A', 'B']);
    expect(workbook.sheets[workbook.activeSheet]!.id).toBe(b.id);
    expect(workbook.activeSheet).toBe(2);

    moveSheet(workbook, b.id, 0);
    expect(workbook.sheets.map((s) => s.name)).toEqual(['B', 'C', 'A']);
    expect(workbook.activeSheet).toBe(0);

    moveSheet(workbook, a.id, 99);
    expect(workbook.sheets[2]!.id).toBe(a.id);
    expect(() => moveSheet(workbook, a.id, Number.NaN)).toThrow(RangeError);
    expect(() => moveSheet(workbook, a.id, Number.POSITIVE_INFINITY)).toThrow(RangeError);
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
    expect(() => setCell(sheet, 'A1', { t: 'n', v: Number.NaN })).toThrow(/finite/);
    expect(() => setCell(sheet, 'A1', { t: 'd', v: Number.POSITIVE_INFINITY })).toThrow(/finite/);
    expect(() => setCell(sheet, 'A1', { t: 'z', v: 1 })).toThrow(/cannot hold a value/);
    expect(() => setCell(sheet, 'A1', { t: 'e', v: 'boom' })).toThrow(/Excel error value/);
    expect(() => setCell(sheet, 'nope', { t: 'n', v: 1 })).toThrow(/Invalid cell address/);
  });

  it('canonicalizes A1 keys across reads, writes, formulas, and deletes', () => {
    const sheet = createSheet('S');
    setCellValue(sheet, 'a1', 10);
    expect(sheet.cells.has('A1')).toBe(true);
    expect(sheet.cells.size).toBe(1);
    expect(getCell(sheet, '$A$1')).toEqual({ t: 'n', v: 10 });
    expect(getCellValue(sheet, '$a$1')).toBe(10);
    setCell(sheet, '$a$1', { t: 'n', v: 20, s: 2, z: '0.00' });
    expect(sheet.cells.size).toBe(1);
    setFormula(sheet, '$a$1', '=B1+1');
    expect(sheet.cells.get('A1')).toEqual({ t: 'n', f: 'B1+1', s: 2, z: '0.00' });
    deleteCell(sheet, '$A$1');
    expect(sheet.cells.size).toBe(0);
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

  it('writes a block of values atomically and handles jagged rows', () => {
    const sheet = createSheet('S');
    const written = writeRows(sheet, { row: 1, col: 1 }, [
      ['a', 1, true],
      ['b', 2, null],
    ]);
    expect(describeRange(sheet, written)).toBe('S!B2:D3');
    expect(getCellValue(sheet, 'B2')).toBe('a');
    expect(getCellValue(sheet, 'D3')).toBeUndefined();
    expect(() => writeRows(sheet, { row: 0, col: 0 }, [])).toThrow(/at least one row/);

    // Invalid value on a later row leaves the worksheet completely untouched.
    expect(() => writeRows(sheet, { row: 1, col: 1 }, [['changed'], [Number.NaN]])).toThrow(TypeError);
    expect(getCellValue(sheet, 'B2')).toBe('a');
    expect(() => writeRows(sheet, { row: 1_048_575, col: 0 }, [['r1'], ['r2']])).toThrow(RangeError);

    // Shorter rows in a jagged array clear trailing cells inside the rectangle.
    setCellValue(sheet, 'C3', 99);
    writeRows(sheet, { row: 1, col: 1 }, [['x', 'y'], ['z']]);
    expect(getCellValue(sheet, 'B3')).toBe('z');
    expect(getCell(sheet, 'C3')).toBeUndefined();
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

  it('keeps a value, number format, or hyperlink on a blank cell when its style is cleared', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 7);
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { font: { italic: true } });
    applyStyleToRange(workbook, sheet, parseRange('A1')!, null);
    expect(getCell(sheet, 'A1')).toEqual({ t: 'n', v: 7 });

    setCell(sheet, 'B1', { t: 'z', s: 1, z: '0.00' });
    setCell(sheet, 'C1', { t: 'z', s: 1, l: { target: 'https://example.com' } });
    applyStyleToRange(workbook, sheet, parseRange('B1:C1')!, null);
    expect(getCell(sheet, 'B1')).toEqual({ t: 'z', z: '0.00' });
    expect(getCell(sheet, 'C1')).toEqual({ t: 'z', l: { target: 'https://example.com' } });
  });
});

describe('cloning', () => {
  it('produces a structurally independent copy', () => {
    const workbook = createEmptyWorkbook();
    workbook.preservedWorkbookNamespaces = { xr2: 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2' };
    const sheet = workbook.sheets[0]!;
    sheet.preservedSheetNamespaces = { xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' };
    sheet.selections = [{ pane: 'bottomRight', activeCell: 'B2', sqref: 'B2:C3' }];
    sheet.preservedViewAttributes = new Map([['tabSelected', '1']]);
    sheet.splitPanes = { x: 2000, y: 1500, topLeftCell: 'B2', activePane: 'bottomRight' };
    setCellValue(sheet, 'A1', 1);
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { font: { bold: true } });
    sheet.merges.push(parseRange('A1:B2')!);
    sheet.hiddenRows.add(3);
    const copy = cloneWorkbook(workbook);

    setCellValue(sheet, 'A1', 99);
    sheet.cells.delete('A1');
    sheet.hiddenRows.add(4);
    workbook.styles.cellXfs[1]!.font!.bold = false;
    workbook.styles.cellXfs.push({ font: { italic: true } });
    workbook.preservedWorkbookNamespaces.xr2 = 'changed';
    sheet.preservedSheetNamespaces.xdr = 'changed';
    sheet.selections[0]!.activeCell = 'Z9';
    sheet.preservedViewAttributes.set('tabSelected', '0');
    sheet.splitPanes.x = 9999;

    expect(copy.sheets[0]!.cells.get('A1')).toEqual({ t: 'n', v: 1, s: 1 });
    expect(copy.sheets[0]!.hiddenRows.has(4)).toBe(false);
    expect(copy.styles.cellXfs).toHaveLength(2);
    expect(copy.styles.cellXfs[1]!.font?.bold).toBe(true);
    expect(copy.preservedWorkbookNamespaces).toEqual({
      xr2: 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
    });
    expect(copy.sheets[0]!.preservedSheetNamespaces).toEqual({
      xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
    });
    expect(copy.sheets[0]!.selections).toEqual([{ pane: 'bottomRight', activeCell: 'B2', sqref: 'B2:C3' }]);
    expect(copy.sheets[0]!.preservedViewAttributes?.get('tabSelected')).toBe('1');
    expect(copy.sheets[0]!.splitPanes?.x).toBe(2000);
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
