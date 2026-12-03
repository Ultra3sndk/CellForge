/**
 * Structured-table helpers: create, keep cells coherent, resize, resolve references.
 */

import { describe, expect, it } from 'vitest';

import {
  MAX_ROW_INDEX,
  addTable,
  cloneWorkbook,
  createEmptyWorkbook,
  createTable,
  expandStructuredReferences,
  insertTable,
  isValidTableName,
  parseRange,
  removeTable,
  renameTable,
  resizeTable,
  resolveStructuredReference,
  setCell,
  setCellValue,
  setFormula,
  setTableTotals,
  syncTableCells,
  tableAt,
  tableRows,
  uniqueColumnNames,
  uniqueTableName,
  updateTable,
} from '../src/index.js';

function sampleWorkbook() {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Region');
  setCellValue(sheet, 'B1', 'Sales');
  setCellValue(sheet, 'A2', 'East');
  setCellValue(sheet, 'B2', 10);
  setCellValue(sheet, 'A3', 'West');
  setCellValue(sheet, 'B3', 30);
  setCellValue(sheet, 'A4', 'North');
  setCellValue(sheet, 'B4', 20);
  return { workbook, sheet };
}

describe('table names', () => {
  it('follows Excel naming rules', () => {
    for (const valid of ['Table1', 'Ventes_2026', '_x', 'Données', 'A.B']) expect(isValidTableName(valid), valid).toBe(true);
    for (const invalid of ['', '1abc', 'A1', 'AB12', 'R', 'C', 'R1C1', 'with space', 'a-b']) {
      expect(isValidTableName(invalid), invalid).toBe(false);
    }
  });

  it('picks the next free name, skips defined names, avoids A1 addresses, and respects the 255-char limit', () => {
    const { workbook, sheet } = sampleWorkbook();
    expect(uniqueTableName(workbook)).toBe('Table1');
    insertTable(workbook, sheet, { range: 'A1:B4' });
    expect(uniqueTableName(workbook)).toBe('Table2');
    workbook.definedNames.push({ name: 'Table2', refersTo: 'Data!$A$1' });
    expect(uniqueTableName(workbook)).toBe('Table3');

    workbook.definedNames.push({ name: 'Q', refersTo: 'Data!$A$1' });
    const qNext = uniqueTableName(workbook, 'Q');
    expect(isValidTableName(qNext)).toBe(true);
    expect(qNext).toBe('Q_2');

    const longName = 'T'.repeat(255);
    workbook.definedNames.push({ name: longName, refersTo: 'Data!$A$1' });
    const longNext = uniqueTableName(workbook, longName);
    expect(longNext.length).toBeLessThanOrEqual(255);
    expect(isValidTableName(longNext)).toBe(true);
  });

  it('makes column names unique the way Excel does', () => {
    expect(uniqueColumnNames(['A', 'a', '', 'A'])).toEqual(['A', 'a2', 'Column3', 'A3']);
  });
});

describe('createTable', () => {
  it('names the columns from the header cells and keeps the sheet untouched', () => {
    const { workbook, sheet } = sampleWorkbook();
    const before = sheet.cells.size;
    const table = createTable(workbook, sheet, { range: 'A1:B4', name: 'Ventes' });
    expect(table.name).toBe('Ventes');
    expect(table.ref).toBe('A1:B4');
    expect(table.columns.map((column) => column.name)).toEqual(['Region', 'Sales']);
    expect(table.styleName).toBe('TableStyleMedium2');
    expect(table.showRowStripes).toBe(true);
    expect(sheet.cells.size).toBe(before);
    expect(sheet.tables).toBeUndefined();
  });

  it('writes headers as text when the table is added', () => {
    const { workbook, sheet } = sampleWorkbook();
    setCellValue(sheet, 'A1', 2024);
    setCellValue(sheet, 'B1', null);
    const table = insertTable(workbook, sheet, { range: 'A1:B4' });
    expect(table.columns.map((column) => column.name)).toEqual(['2024', 'Column2']);
    expect(sheet.cells.get('A1')).toMatchObject({ t: 's', v: '2024' });
    expect(sheet.cells.get('B1')).toMatchObject({ t: 's', v: 'Column2' });
  });

  it('rejects bad names, overlaps, merges and ranges that are too small', () => {
    const { workbook, sheet } = sampleWorkbook();
    insertTable(workbook, sheet, { range: 'A1:B4', name: 'Ventes' });
    expect(() => createTable(workbook, sheet, { range: 'A1:B4', name: 'Autre' })).toThrow(/overlaps table Ventes/);
    expect(() => createTable(workbook, sheet, { range: 'D1:E4', name: 'ventes' })).toThrow(/already used/);
    expect(() => createTable(workbook, sheet, { range: 'D1:E4', name: 'A1' })).toThrow(/Invalid table name/);
    expect(() => createTable(workbook, sheet, { range: 'D1:E1' })).toThrow(/header row/);
    sheet.merges.push(parseRange('G1:H1')!);
    expect(() => createTable(workbook, sheet, { range: 'G1:H4' })).toThrow(/merged/);
  });

  it('drops a sheet filter that the table now owns', () => {
    const { workbook, sheet } = sampleWorkbook();
    sheet.autoFilter = parseRange('A1:B4')!;
    insertTable(workbook, sheet, { range: 'A1:B4' });
    expect(sheet.autoFilter).toBeUndefined();
  });

  it('adds a totals row with a label and a SUBTOTAL over the data', () => {
    const { workbook, sheet } = sampleWorkbook();
    setCellValue(sheet, 'A5', null);
    const table = insertTable(workbook, sheet, { range: 'A1:B5', totalsRow: true });
    expect(table.columns[0]).toMatchObject({ totalsRowLabel: 'Total' });
    expect(table.columns[1]).toMatchObject({ totalsRowFunction: 'sum' });
    expect(sheet.cells.get('A5')).toMatchObject({ t: 's', v: 'Total' });
    expect(sheet.cells.get('B5')?.f).toBe('SUBTOTAL(109,B2:B4)');
    expect(tableRows(table)).toEqual({ header: 0, dataStart: 1, dataEnd: 3, totals: 4 });

    // Explicit 'none' on column 0 suppresses the default 'Total' label.
    const second = createEmptyWorkbook({ firstSheetName: 'S' });
    const s = second.sheets[0]!;
    setCellValue(s, 'A1', 'Region');
    setCellValue(s, 'B1', 'Sales');
    setCellValue(s, 'A2', 'East');
    setCellValue(s, 'B2', 10);
    const quiet = insertTable(second, s, { range: 'A1:B3', totalsRow: true, totals: { Region: 'none' } });
    expect(quiet.columns[0]!.totalsRowLabel).toBeUndefined();
    expect(s.cells.has('A3')).toBe(false);
  });
});

describe('table edits', () => {
  it('toggles the totals row, checks bounds/overlaps/merges, respects none on col 0, and preserves z/l', () => {
    const { workbook, sheet } = sampleWorkbook();
    const table = insertTable(workbook, sheet, { range: 'A1:B4' });
    setCellValue(sheet, 'A5', 'occupé');
    expect(() => setTableTotals(sheet, table, true)).toThrow(/not empty/);
    setCellValue(sheet, 'A5', null);

    // Rejects overlap with a merge or another table below.
    sheet.merges.push(parseRange('A5:B5')!);
    expect(() => setTableTotals(sheet, table, true)).toThrow(/merged/);
    sheet.merges.pop();

    const below = createTable(workbook, sheet, { range: 'A5:B6', name: 'Below' });
    sheet.tables!.push(below);
    expect(() => setTableTotals(sheet, table, true)).toThrow(/overlaps table Below/);
    sheet.tables!.pop();

    setTableTotals(sheet, table, true, { Region: 'none', Sales: 'average' });
    expect(table.ref).toBe('A1:B5');
    expect(table.columns[0]!.totalsRowLabel).toBeUndefined();
    expect(sheet.cells.get('B5')?.f).toBe('SUBTOTAL(101,B2:B4)');

    // Preserves z and l when syncing, and cleans SUBTOTAL when switching back to 'none'.
    setCell(sheet, 'B5', { t: 'n', f: 'SUBTOTAL(101,B2:B4)', s: 2, z: '0.00', l: { target: 'https://example.com' } });
    table.columns[1]!.totalsRowFunction = 'none';
    syncTableCells(sheet, table);
    expect(sheet.cells.get('B5')).toEqual({ t: 'z', s: 2, z: '0.00', l: { target: 'https://example.com' } });

    setTableTotals(sheet, table, false);
    expect(table.ref).toBe('A1:B4');
    expect(sheet.cells.has('B5')).toBe(false);
    expect(table.columns.some((column) => column.totalsRowFunction !== undefined)).toBe(false);

    // Refuses extending totals row beyond MAX_ROW_INDEX.
    const bottomWb = createEmptyWorkbook();
    const bottomSheet = bottomWb.sheets[0]!;
    const bottomTable = insertTable(bottomWb, bottomSheet, {
      range: { start: { row: MAX_ROW_INDEX - 1, col: 0 }, end: { row: MAX_ROW_INDEX, col: 1 } },
    });
    expect(() => setTableTotals(bottomSheet, bottomTable, true)).toThrow(/row limit/);
  });

  it('resizes from the top-left corner, rejects inverted corners and merges, and names new columns', () => {
    const { workbook, sheet } = sampleWorkbook();
    const table = insertTable(workbook, sheet, { range: 'A1:B4' });
    setCellValue(sheet, 'C1', 'Cost');
    resizeTable(sheet, table, 'C6');
    expect(table.ref).toBe('A1:C6');
    expect(table.columns.map((column) => column.name)).toEqual(['Region', 'Sales', 'Cost']);
    sheet.merges.push(parseRange('D1:D2')!);
    expect(() => resizeTable(sheet, table, 'D6')).toThrow(/merged/);
    sheet.merges.pop();
    resizeTable(sheet, table, 'A3');
    expect(table.columns).toHaveLength(1);
    expect(() => resizeTable(sheet, table, 'A1')).toThrow(/no data row/);

    // Rejects a corner that precedes the table's top-left cell.
    const offset = insertTable(workbook, sheet, { range: 'C3:D5', name: 'Offset' });
    expect(() => resizeTable(sheet, offset, 'B2')).toThrow(/precede/);
    expect(() => resizeTable(sheet, offset, 'D2')).toThrow(/precede/);
    expect(() => resizeTable(sheet, offset, 'B5')).toThrow(/precede/);
  });

  it('finds, renames (updating structured references), updates and removes a table', () => {
    const { workbook, sheet } = sampleWorkbook();
    const table = insertTable(workbook, sheet, { range: 'A1:B4', name: 'Ventes' });
    setFormula(sheet, 'D1', 'SUM(Ventes[Sales])+SUM(ventes[[#Headers],[Sales]])+"Ventes[Sales]"');
    workbook.definedNames.push({ name: 'TotalVentes', refersTo: 'SUM(Ventes[Sales])' });
    expect(tableAt(sheet, 'B3')).toBe(table);
    expect(tableAt(sheet, 'D3')).toBeUndefined();
    renameTable(workbook, table, 'Chiffres');
    expect(sheet.tables?.[0]?.name).toBe('Chiffres');
    expect(sheet.cells.get('D1')?.f).toBe('SUM(Chiffres[Sales])+SUM(Chiffres[[#Headers],[Sales]])+"Ventes[Sales]"');
    expect(workbook.definedNames[0]?.refersTo).toBe('SUM(Chiffres[Sales])');
    expect(() => renameTable(workbook, table, '1x')).toThrow();
    const edited = { ...table, columns: [{ name: 'Zone' }, { name: 'Sales' }] };
    expect(updateTable(sheet, edited)).toBe(true);
    expect(sheet.cells.get('A1')).toMatchObject({ v: 'Zone' });
    expect(removeTable(sheet, table.id)).toBe(true);
    expect(sheet.tables).toBeUndefined();
    expect(removeTable(sheet, table.id)).toBe(false);
    expect(sheet.cells.get('A1')).toBeDefined();
  });

  it('is copied by cloneWorkbook', () => {
    const { workbook, sheet } = sampleWorkbook();
    insertTable(workbook, sheet, { range: 'A1:B4', name: 'Ventes' });
    const copy = cloneWorkbook(workbook);
    copy.sheets[0]!.tables![0]!.columns[0]!.name = 'Autre';
    copy.sheets[0]!.tables![0]!.name = 'Copie';
    expect(sheet.tables?.[0]?.columns[0]?.name).toBe('Region');
    expect(sheet.tables?.[0]?.name).toBe('Ventes');
  });

  it('add keeps the table list in order', () => {
    const { workbook, sheet } = sampleWorkbook();
    const first = createTable(workbook, sheet, { range: 'A1:B4', name: 'Un' });
    addTable(sheet, first);
    const second = createTable(workbook, sheet, { range: 'D1:E3', name: 'Deux' });
    addTable(sheet, second);
    expect(sheet.tables?.map((table) => table.name)).toEqual(['Un', 'Deux']);
  });
});

describe('structured references', () => {
  function withTotals() {
    const { workbook, sheet } = sampleWorkbook();
    setCellValue(sheet, 'A5', null);
    insertTable(workbook, sheet, { range: 'A1:B5', name: 'Ventes', totalsRow: true });
    return { workbook, sheet };
  }

  it('resolves columns, sections and spans to A1', () => {
    const { workbook } = withTotals();
    expect(resolveStructuredReference(workbook, 'Ventes[Sales]')).toBe('Data!$B$2:$B$4');
    expect(resolveStructuredReference(workbook, 'ventes[[#Headers],[Sales]]')).toBe('Data!$B$1');
    expect(resolveStructuredReference(workbook, 'Ventes[[#Totals],[Sales]]')).toBe('Data!$B$5');
    expect(resolveStructuredReference(workbook, 'Ventes[#All]')).toBe('Data!$A$1:$B$5');
    expect(resolveStructuredReference(workbook, 'Ventes[#Data]')).toBe('Data!$A$2:$B$4');
    expect(resolveStructuredReference(workbook, 'Ventes[]')).toBe('Data!$A$2:$B$4');
    expect(resolveStructuredReference(workbook, 'Ventes[[Region]:[Sales]]')).toBe('Data!$A$2:$B$4');
    expect(resolveStructuredReference(workbook, 'Ventes[[Region] : [Sales]]')).toBe('Data!$A$2:$B$4');
    expect(resolveStructuredReference(workbook, 'Ventes[[#Headers], [Sales]]')).toBe('Data!$B$1');
    expect(resolveStructuredReference(workbook, 'Ventes[[#Headers],[#Data],[Sales]]')).toBe('Data!$B$1:$B$4');
    expect(resolveStructuredReference(workbook, 'Ventes[[#Headers],[#Totals]]')).toBeUndefined();
    expect(resolveStructuredReference(workbook, 'Ventes[[#Headers],[#Totals],[Sales]]')).toBeUndefined();
    expect(resolveStructuredReference(workbook, 'Ventes[#Inconnue]')).toBeUndefined();
    expect(resolveStructuredReference(workbook, 'Ventes[[#Headers]:[Sales]]')).toBeUndefined();
    expect(resolveStructuredReference(workbook, 'Ventes[[Region]:[Sales]:[Sales]]')).toBeUndefined();
    expect(resolveStructuredReference(workbook, 'Ventes[[Region],[Sales]]')).toBeUndefined();
    expect(resolveStructuredReference(workbook, 'Ventes[Inconnue]')).toBeUndefined();
    expect(resolveStructuredReference(workbook, 'Rien[Sales]')).toBeUndefined();
  });

  it('resolves this-row forms with a context', () => {
    const { workbook, sheet } = withTotals();
    const context = { sheet, row: 2, col: 3 };
    expect(resolveStructuredReference(workbook, 'Ventes[@Sales]', context)).toBe('Data!$B$3');
    expect(resolveStructuredReference(workbook, 'Ventes[[#This Row],[Sales]]', context)).toBe('Data!$B$3');
    expect(resolveStructuredReference(workbook, 'Ventes[@Sales]')).toBeUndefined();
  });

  it('honours the apostrophe escape for special characters', () => {
    const { workbook, sheet } = sampleWorkbook();
    setCellValue(sheet, 'B1', 'Prix [€]');
    insertTable(workbook, sheet, { range: 'A1:B4', name: 'Ventes' });
    expect(resolveStructuredReference(workbook, "Ventes[Prix '[€']]")).toBe('Data!$B$2:$B$4');
  });

  it('rewrites references inside a formula and leaves the rest alone', () => {
    const { workbook, sheet } = withTotals();
    expect(expandStructuredReferences(workbook, '=SUM(Ventes[Sales])*2')).toBe('=SUM(Data!$B$2:$B$4)*2');
    expect(expandStructuredReferences(workbook, 'SUM(Ventes[Sales])+"Ventes[Sales]"')).toBe(
      'SUM(Data!$B$2:$B$4)+"Ventes[Sales]"',
    );
    expect(expandStructuredReferences(workbook, "'Ventes'!A1+Ventes[Inconnue]")).toBe("'Ventes'!A1+Ventes[Inconnue]");
    expect(expandStructuredReferences(workbook, '[1]Feuil1!A1')).toBe('[1]Feuil1!A1');
    expect(expandStructuredReferences(workbook, '[@Sales]*2', { sheet, row: 1, col: 1 })).toBe('Data!$B$2*2');
    expect(expandStructuredReferences(workbook, '=SUM(Data!Ventes[Sales])')).toBe('=SUM(Data!$B$2:$B$4)');
    expect(expandStructuredReferences(workbook, '=SUM([1]Data!Ventes[Sales])')).toBe('=SUM([1]Data!Ventes[Sales])');

    // A table with a column named "1" must not corrupt `[1]Sheet1!A1` or `[1]!Name`.
    const numericColWb = createEmptyWorkbook({ firstSheetName: 'S' });
    const numSheet = numericColWb.sheets[0]!;
    setCellValue(numSheet, 'A1', '1');
    setCellValue(numSheet, 'A2', 42);
    insertTable(numericColWb, numSheet, { range: 'A1:A2', name: 'T' });
    expect(expandStructuredReferences(numericColWb, '=SUM([1]Sheet1!A1)', { sheet: numSheet, row: 1, col: 0 })).toBe(
      '=SUM([1]Sheet1!A1)',
    );
    expect(expandStructuredReferences(numericColWb, '=[1]!TaxRate', { sheet: numSheet, row: 1, col: 0 })).toBe(
      '=[1]!TaxRate',
    );
  });
});
