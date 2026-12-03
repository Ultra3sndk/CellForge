/**
 * Pivot tables: create, round-trip, and re-read as real OOXML parts.
 */

import { readFileSync, writeFileSync, mkdirSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

import { strFromU8, unzipSync } from 'fflate';
import {
  createEmptyWorkbook,
  createPivotTable,
  refreshPivot,
  setCellValue,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';

const here = dirname(fileURLToPath(import.meta.url));
const cacheDir = join(here, '../../../.cache');

function sampleWorkbook() {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Region');
  setCellValue(sheet, 'B1', 'Product');
  setCellValue(sheet, 'C1', 'Sales');
  setCellValue(sheet, 'A2', 'East');
  setCellValue(sheet, 'B2', 'A');
  setCellValue(sheet, 'C2', 10);
  setCellValue(sheet, 'A3', 'West');
  setCellValue(sheet, 'B3', 'A');
  setCellValue(sheet, 'C3', 30);
  setCellValue(sheet, 'A4', 'East');
  setCellValue(sheet, 'B4', 'B');
  setCellValue(sheet, 'C4', 20);
  const pivot = createPivotTable(workbook, sheet, {
    sourceRange: 'A1:C4',
    rowFields: ['Region'],
    colFields: ['Product'],
    pageFields: [],
    dataFields: [{ name: 'Sales', aggregation: 'sum', caption: 'Sum of Sales' }],
    location: 'E1',
    name: 'SalesPivot',
  });
  refreshPivot(workbook, sheet, pivot);
  sheet.pivots = [pivot];
  return workbook;
}

describe('pivot model write/read', () => {
  it('round-trips an editable pivot table', async () => {
    const workbook = sampleWorkbook();
    const bytes = await writeWorkbook(workbook);
    const archive = unzipSync(bytes);
    expect(Object.keys(archive).some((name) => name.includes('pivotTable'))).toBe(true);
    expect(Object.keys(archive).some((name) => name.includes('pivotCacheDefinition'))).toBe(true);
    expect(strFromU8(archive['xl/workbook.xml']!)).toContain('<pivotCaches>');
    // Per ECMA-376 CT_Worksheet, pivot tables link via worksheet .rels and pivotTableN.xml.rels,
    // never via an illegal <pivotTables> child inside sheet1.xml.
    expect(strFromU8(archive['xl/worksheets/sheet1.xml']!)).not.toContain('<pivotTables');
    expect(strFromU8(archive['xl/worksheets/_rels/sheet1.xml.rels']!)).toContain('pivotTable1.xml');
    expect(strFromU8(archive['xl/pivotTables/_rels/pivotTable1.xml.rels']!)).toContain('pivotCacheDefinition1.xml');

    const { model, report } = await readWorkbook(bytes);
    const pivot = model.sheets[0]?.pivots?.[0];
    expect(pivot).toBeDefined();
    expect(pivot!.name).toBe('SalesPivot');
    expect(pivot!.rowFields).toContain('Region');
    expect(pivot!.colFields).toContain('Product');
    expect(pivot!.dataFields[0]?.name).toBe('Sales');
    expect(report.preserved.some((entry) => entry.feature === 'pivotTables')).toBe(true);

    const again = await writeWorkbook(model);
    const reread = await readWorkbook(again);
    expect(reread.model.sheets[0]?.pivots?.[0]?.name).toBe('SalesPivot');
  });

  it('keeps an imported pivot part when fields cannot be reshaped', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    workbook.sheets[0]!.pivots = [
      {
        id: 'pivot-raw',
        name: 'RawPivot',
        cacheId: 7,
        sourceRef: 'A1:B2',
        location: 'D1',
        rowFields: [],
        colFields: [],
        pageFields: [],
        dataFields: [{ name: 'A', aggregation: 'sum' }],
        editable: false,
        rawXml:
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<pivotTableDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
          `name="RawPivot" cacheId="7"><location ref="D1" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>` +
          `<pivotFields count="0"/></pivotTableDefinition>`,
        rawCacheDefinitionXml:
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ` +
          `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" ` +
          `refreshedBy="CellForge" recordCount="0">` +
          `<cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="S"/></cacheSource>` +
          `<cacheFields count="0"/></pivotCacheDefinition>`,
        rawCacheRecordsXml:
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="0"/>`,
      },
    ];
    const bytes = await writeWorkbook(workbook);
    const { model } = await readWorkbook(bytes);
    const pivot = model.sheets[0]?.pivots?.[0];
    expect(pivot?.name).toBe('RawPivot');
    expect(pivot?.rawXml).toContain('RawPivot');
  });
});

describe('openpyxl pivot fixture', () => {
  it('writes a sample the openpyxl verifier can load', async () => {
    const workbook = sampleWorkbook();
    const bytes = await writeWorkbook(workbook);
    mkdirSync(cacheDir, { recursive: true });
    const path = join(cacheDir, 'pivot-sample.xlsx');
    writeFileSync(path, bytes);
    // Presence of the file is enough for the Python harness; load smoke-check here
    // only when the venv exists.
    const venvPython = join(cacheDir, 'venv/bin/python');
    try {
      readFileSync(venvPython);
    } catch {
      return;
    }
    const { spawnSync } = await import('node:child_process');
    const result = spawnSync(venvPython, [join(here, '../../../tools/xlsx-verify/verify_pivots.py'), path], {
      encoding: 'utf8',
    });
    expect(result.status, result.stdout + result.stderr).toBe(0);
  });
});
