/**
 * Structured-table helpers: create, keep cells coherent, resize, resolve references.
 */

import { describe, expect, it } from 'vitest';

import {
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
  setCellValue,
  setTableTotals,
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

  it('picks the next free name and skips defined names', () => {
    const { workbook, sheet } = sampleWorkbook();
    expect(uniqueTableName(workbook)).toBe('Table1');
    insertTable(workbook, sheet, { range: 'A1:B4' });
    expect(uniqueTableName(workbook)).toBe('Table2');
    workbook.definedNames.push({ name: 'Table2', refersTo: 'Data!$A$1' });
    expect(uniqueTableName(workbook)).toBe('Table3');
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
  });
});

describe('table edits', () => {
  it('toggles the totals row, refusing to overwrite what is below', () => {
    const { workbook, sheet } = sampleWorkbook();
    const table = insertTable(workbook, sheet, { range: 'A1:B4' });
    setCellValue(sheet, 'A5', 'occupé');
    expect(() => setTableTotals(sheet, table, true)).toThrow(/not empty/);
    setCellValue(sheet, 'A5', null);
    setTableTotals(sheet, table, true, { Sales: 'average' });
    expect(table.ref).toBe('A1:B5');
    expect(sheet.cells.get('B5')?.f).toBe('SUBTOTAL(101,B2:B4)');
    setTableTotals(sheet, table, false);
    expect(table.ref).toBe('A1:B4');
    expect(sheet.cells.has('B5')).toBe(false);
    expect(table.columns.some((column) => column.totalsRowFunction !== undefined)).toBe(false);
  });

  it('resizes from the top-left corner and names new columns', () => {
    const { workbook, sheet } = sampleWorkbook();
    const table = insertTable(workbook, sheet, { range: 'A1:B4' });
    setCellValue(sheet, 'C1', 'Cost');
    resizeTable(sheet, table, 'C6');
    expect(table.ref).toBe('A1:C6');
    expect(table.columns.map((column) => column.name)).toEqual(['Region', 'Sales', 'Cost']);
    resizeTable(sheet, table, 'A3');
    expect(table.columns).toHaveLength(1);
    expect(() => resizeTable(sheet, table, 'A1')).toThrow(/no data row/);
  });

  it('finds, renames, updates and removes a table', () => {
    const { workbook, sheet } = sampleWorkbook();
    const table = insertTable(workbook, sheet, { range: 'A1:B4', name: 'Ventes' });
    expect(tableAt(sheet, 'B3')).toBe(table);
    expect(tableAt(sheet, 'D3')).toBeUndefined();
    renameTable(workbook, table, 'Chiffres');
    expect(sheet.tables?.[0]?.name).toBe('Chiffres');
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
    expect(resolveStructuredReference(workbook, 'Ventes[[Region]:[Sales]]')).toBe('Data!$A$2:$B$4');
    expect(resolveStructuredReference(workbook, 'Ventes[[#Headers],[#Data],[Sales]]')).toBe('Data!$B$1:$B$4');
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
  });
});
