/**
 * Structured tables: written as real `xl/tables` parts, lifted back when this
 * application wrote them, left byte for byte alone when anyone else did.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  createChart,
  createEmptyWorkbook,
  insertTable,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import type { CompatibilityReport } from '../src/report.js';
import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';
import { worksheetChildren, CELLFORGE_EXT_URI } from '../src/package-parts.js';
import { parseTable, serializeTable } from '../src/tables.js';

function sampleWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Region');
  setCellValue(sheet, 'B1', 'Sales');
  setCellValue(sheet, 'A2', 'East');
  setCellValue(sheet, 'B2', 10);
  setCellValue(sheet, 'A3', 'West');
  setCellValue(sheet, 'B3', 30);
  insertTable(workbook, sheet, { range: 'A1:B3', name: 'Ventes' });
  return workbook;
}

function text(archive: Record<string, Uint8Array>, name: string): string {
  const bytes = archive[name];
  if (bytes === undefined) throw new Error(`missing part ${name}`);
  return strFromU8(bytes);
}

describe('table part', () => {
  it('serializes deterministically and parses back to the same part', () => {
    const workbook = sampleWorkbook();
    const table = workbook.sheets[0]!.tables![0]!;
    const xml = serializeTable(table, 3);
    expect(xml).toContain('id="3" name="Ventes" displayName="Ventes" ref="A1:B3"');
    expect(xml).toContain('<autoFilter ref="A1:B3"/>');
    expect(xml).toContain('<tableColumn id="1" name="Region"/>');
    expect(xml).toContain('<tableStyleInfo name="TableStyleMedium2"');
    expect(xml).toContain(CELLFORGE_EXT_URI);
    const parsed = parseTable(xml)!;
    expect(parsed.id).toBe(3);
    expect(serializeTable(parsed.table, parsed.id)).toBe(xml);
  });

  it('keeps the autoFilter off the totals row and escapes names', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'A & <B>');
    setCellValue(sheet, 'B1', 'N');
    setCellValue(sheet, 'B2', 1);
    const table = insertTable(workbook, sheet, { range: 'A1:B3', totalsRow: true });
    const xml = serializeTable(table, 1);
    expect(xml).toContain('name="A &amp; &lt;B&gt;"');
    expect(xml).toContain('<autoFilter ref="A1:B2"/>');
    expect(xml).toContain('totalsRowCount="1"');
    expect(xml).toContain('totalsRowFunction="sum"');
    expect(parseTable(xml)?.table.columns[0]?.name).toBe('A & <B>');
    expect(serializeTable(parseTable(xml)!.table, 1)).toBe(xml);
  });
});

describe('table round trip', () => {
  it('writes the part, its relationship, its content type and the sheet element', async () => {
    const bytes = await writeWorkbook(sampleWorkbook());
    const archive = unzipSync(bytes);
    expect(Object.keys(archive)).toContain('xl/tables/table1.xml');
    expect(text(archive, '[Content_Types].xml')).toContain(
      'PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"',
    );
    expect(text(archive, 'xl/worksheets/_rels/sheet1.xml.rels')).toMatch(/relationships\/table"[^>]*Target="\.\.\/tables\/table1\.xml"/);
    expect(text(archive, 'xl/worksheets/sheet1.xml')).toMatch(/<tableParts count="1"><tablePart r:id="cftb1"\/><\/tableParts>/);
    // The header cells carry the column names as shared strings.
    expect(text(archive, 'xl/sharedStrings.xml')).toContain('Region');
  });

  it('lifts a table this application wrote and writes it again unchanged', async () => {
    const first = await writeWorkbook(sampleWorkbook());
    const { model, report } = await readWorkbook(first);
    const table = model.sheets[0]?.tables?.[0];
    expect(table).toMatchObject({
      name: 'Ventes',
      ref: 'A1:B3',
      headerRow: true,
      totalsRow: false,
      styleName: 'TableStyleMedium2',
      showRowStripes: true,
    });
    expect(table?.columns.map((column) => column.name)).toEqual(['Region', 'Sales']);
    // Lifted, so no longer carried: nothing is written twice.
    expect([...model.preservedParts.keys()].some((name) => name.startsWith('xl/tables/'))).toBe(false);
    expect(model.sheets[0]?.preservedElements.has('tableParts')).toBe(false);
    expect(report.preserved.some((entry) => entry.feature === 'tables')).toBe(true);

    const second = await writeWorkbook(model);
    expect(text(unzipSync(second), 'xl/tables/table1.xml')).toBe(text(unzipSync(first), 'xl/tables/table1.xml'));
    const again = await readWorkbook(second);
    expect(again.model.sheets[0]?.tables).toHaveLength(1);
  });

  it('round-trips a totals row with a custom formula', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'Item');
    setCellValue(sheet, 'B1', 'Qty');
    setCellValue(sheet, 'A2', 'x');
    setCellValue(sheet, 'B2', 4);
    const table = insertTable(workbook, sheet, { range: 'A1:B3', name: 'T', totalsRow: true });
    table.columns[1]!.totalsRowFunction = 'custom';
    table.columns[1]!.totalsRowFormula = 'SUM(T[Qty])*2';
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    const lifted = model.sheets[0]?.tables?.[0];
    expect(lifted?.totalsRow).toBe(true);
    expect(lifted?.columns[0]).toMatchObject({ totalsRowLabel: 'Total' });
    expect(lifted?.columns[1]).toMatchObject({ totalsRowFunction: 'custom', totalsRowFormula: 'SUM(T[Qty])*2' });
    // The totals cell still holds its formula in the sheet.
    expect(model.sheets[0]?.cells.get('B3')?.f).toBeDefined();
  });

  it('follows a header edited in the grid, because Excel repairs a mismatch', async () => {
    const workbook = sampleWorkbook();
    setCellValue(workbook.sheets[0]!, 'B1', 'Montant');
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets[0]?.tables?.[0]?.columns.map((column) => column.name)).toEqual(['Region', 'Montant']);
  });
});

/** Rewrites a part of an archive. */
function patchPart(bytes: Uint8Array, name: string, edit: (xml: string) => string): Uint8Array {
  const archive = unzipSync(bytes);
  archive[name] = strToU8(edit(strFromU8(archive[name]!)));
  return zipSync(archive);
}

describe('tables written by someone else', () => {
  it('leaves a table without the stamp byte for byte alone', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/tables/table1.xml', (xml) =>
      xml.replace(/<extLst>[\s\S]*<\/extLst>/, '').replace('<tableColumns', '\n<tableColumns'),
    );
    const { model } = await readWorkbook(stripped);
    expect(model.sheets[0]?.tables).toBeUndefined();
    const original = text(unzipSync(stripped), 'xl/tables/table1.xml');
    expect(strFromU8(model.preservedParts.get('xl/tables/table1.xml')!)).toBe(original);
    expect(model.sheets[0]?.preservedElements.get('tableParts')?.[0]).toContain('<tablePart');

    const rewritten = unzipSync(await writeWorkbook(model));
    const tableName = Object.keys(rewritten).find((name) => name.startsWith('xl/tables/table'))!;
    expect(text(rewritten, tableName)).toBe(original);
    expect(text(rewritten, 'xl/worksheets/sheet1.xml')).toContain('<tableParts count="1">');
  });

  it('does not lift a stamped table once something else was added to it', async () => {
    const edited = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/tables/table1.xml', (xml) =>
      xml.replace('</autoFilter>', '').replace('<autoFilter ref="A1:B3"/>', '<autoFilter ref="A1:B3"><sortState ref="A2:B3"/></autoFilter>'),
    );
    const { model } = await readWorkbook(edited);
    expect(model.sheets[0]?.tables).toBeUndefined();
    expect(strFromU8(model.preservedParts.get('xl/tables/table1.xml')!)).toContain('<sortState');
  });

  it('writes a new table beside a carried one with its own id and name', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/tables/table1.xml', (xml) =>
      xml.replace(/<extLst>[\s\S]*<\/extLst>/, ''),
    );
    const { model } = await readWorkbook(stripped);
    const sheet = model.sheets[0]!;
    setCellValue(sheet, 'D1', 'Cost');
    setCellValue(sheet, 'D2', 1);
    // Same name as the carried table: the write renames ours.
    insertTable(model, sheet, { range: 'D1:D2', name: 'Autre' });
    sheet.tables![0]!.name = 'ventes';

    const archive = unzipSync(await writeWorkbook(model));
    const tables = Object.keys(archive).filter((name) => /^xl\/tables\/table\d+\.xml$/.test(name));
    expect(tables).toHaveLength(2);
    const parsed = tables.map((name) => text(archive, name));
    const ids = parsed.map((xml) => /\bid="(\d+)"/.exec(xml)?.[1]);
    expect(new Set(ids).size).toBe(2);
    expect(parsed.some((xml) => xml.includes('name="ventes_2"'))).toBe(true);
    expect(text(archive, 'xl/worksheets/sheet1.xml')).toContain('<tableParts count="2">');
  });

  it('drops, and reports, a new table that sits on a carried one', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/tables/table1.xml', (xml) =>
      xml.replace(/<extLst>[\s\S]*<\/extLst>/, ''),
    );
    const { model } = await readWorkbook(stripped);
    const sheet = model.sheets[0]!;
    insertTable(model, sheet, { range: 'A1:B3', name: 'Dessus' });
    const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
    const archive = unzipSync(await writeWorkbook(model, { report }));
    expect(Object.keys(archive).filter((name) => /^xl\/tables\/table\d+\.xml$/.test(name))).toHaveLength(1);
    expect(report.degraded.some((entry) => entry.feature === 'tables')).toBe(true);
  });
});

describe('sheet element order', () => {
  it('puts the drawing before the table parts when a chart and a table share a sheet', async () => {
    const workbook = sampleWorkbook();
    const sheet = workbook.sheets[0]!;
    sheet.charts = [createChart(sheet, { type: 'col', dataRange: 'A1:B3' })];
    const archive = unzipSync(await writeWorkbook(workbook));
    const names = worksheetChildren(text(archive, 'xl/worksheets/sheet1.xml')).map((child) => child.name);
    expect(names.indexOf('drawing')).toBeGreaterThan(-1);
    expect(names.indexOf('tableParts')).toBeGreaterThan(names.indexOf('drawing'));
    expect(names.at(-1)).toBe('tableParts');

    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets[0]?.charts).toHaveLength(1);
    expect(model.sheets[0]?.tables).toHaveLength(1);
  });

  it('drops a sheet filter that overlaps a table', async () => {
    const workbook = sampleWorkbook();
    workbook.sheets[0]!.autoFilter = { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } };
    const archive = unzipSync(await writeWorkbook(workbook));
    expect(worksheetChildren(text(archive, 'xl/worksheets/sheet1.xml')).map((child) => child.name)).not.toContain(
      'autoFilter',
    );
  });
});
