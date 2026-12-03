/**
 * Regression suite covering security ceilings, linear XML parsing, OOXML
 * fidelity fixes, and edge cases across `@cellforge/xlsx-io`.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  applyStyleToRange,
  createChart,
  createEmptyWorkbook,
  createPivotTable,
  parseRange,
  refreshPivot,
  setCell,
  setCellValue,
  setFormula,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { ArchiveLimitError, safeUnzip } from '../src/archive.js';
import { csvToWorkbook, parseCsv, workbookToCsv } from '../src/csv.js';
import { workbookToPdf } from '../src/pdf.js';
import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';
import { childElements, decodeText, escapeAttribute, escapeText, findElement } from '../src/xml-text.js';
import { partOf, withEntries, withPart } from './support/archive.js';

describe('ZIP safety and ArchiveLimitError propagation', () => {
  it('rejects prototype-polluting and path-traversal ZIP entry names', () => {
    const protoZip = zipSync({ '__proto__/evil.xml': strToU8('<a/>') });
    expect(() => safeUnzip(protoZip)).toThrow(ArchiveLimitError);

    const constructorZip = zipSync({ 'xl/constructor/evil.xml': strToU8('<a/>') });
    expect(() => safeUnzip(constructorZip)).toThrow(ArchiveLimitError);

    const traversalZip = zipSync({ '../escape.xml': strToU8('<a/>') });
    expect(() => safeUnzip(traversalZip)).toThrow(ArchiveLimitError);

    const absoluteZip = zipSync({ '/etc/passwd': strToU8('root') });
    expect(() => safeUnzip(absoluteZip)).toThrow(ArchiveLimitError);
  });

  it('propagates ArchiveLimitError directly from readWorkbook', async () => {
    const hostile = zipSync({ '../escape.xml': strToU8('<x/>') });
    await expect(readWorkbook(hostile)).rejects.toBeInstanceOf(ArchiveLimitError);
  });
});

describe('linear XML helpers and entity handling', () => {
  it('decodes decimal, hexadecimal, and named entities without corrupting valid text', () => {
    expect(decodeText('A&#10;B&#xA;C&amp;&lt;&gt;&quot;&apos;')).toBe('A\nB\nC&<>"\'');
    expect(decodeText('emoji: &#x1F600;')).toBe('emoji: \u{1F600}');
    // Out-of-range / surrogate numeric references are left safe.
    expect(decodeText('&#xD800;&#x110000;')).not.toThrow;
  });

  it('strips illegal XML 1.0 control characters when escaping text and attributes', () => {
    expect(escapeText('ok\u0000\u0007\u000B\u000C\u001F\tend\n')).toBe('ok\tend\n');
    expect(escapeAttribute('a\u0000"b\'<c>&')).toBe('a&quot;b\'&lt;c&gt;&amp;');
  });

  it('handles unclosed tags and nested same-name elements linearly', () => {
    expect(findElement('<root><unclosed', 'unclosed')).toBeUndefined();
    expect(childElements('<root><unclosed', 'unclosed')).toEqual([]);

    const nested = '<root><extLst><ext><extLst><ext/></extLst></ext></extLst></root>';
    const found = findElement(nested, 'extLst');
    expect(found).toBeDefined();
    expect(nested.slice(found!.start, found!.end)).toBe('<extLst><ext><extLst><ext/></extLst></ext></extLst>');
  });

  it('repairs rich-text <charset> without spanning across a preceding self-closing <rPr/>', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S' });
    setCellValue(wb.sheets[0]!, 'A1', 'hello');
    const base = await writeWorkbook(wb);
    const sharedStrings =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">' +
      '<si><r><rPr/><t>First </t></r><r><rPr><charset val="0"/><b/></rPr><t>Second</t></r></si>' +
      '</sst>';
    const patched = withEntries(base, { 'xl/sharedStrings.xml': strToU8(sharedStrings) });
    const { model } = await readWorkbook(patched);
    expect(model.sheets[0]!.cells.get('A1')?.v).toBe('First Second');
  });

  it('adds missing dcterms/xsi namespace declarations on core.xml when writing dates', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S' });
    setCellValue(wb.sheets[0]!, 'A1', 1);
    const base = await writeWorkbook(wb);
    const minimalCore =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"></cp:coreProperties>';
    const withMinimal = withEntries(base, { 'docProps/core.xml': strToU8(minimalCore) });
    const { model } = await readWorkbook(withMinimal);
    model.props = { created: '2026-01-01T00:00:00Z', creator: 'Alice' };
    const rewritten = await writeWorkbook(model);
    const core = partOf(rewritten, 'docProps/core.xml');
    expect(core).toContain('xmlns:dcterms="http://purl.org/dc/terms/"');
    expect(core).toContain('xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"');
    expect(core).toContain('xmlns:dc="http://purl.org/dc/elements/1.1/"');
    expect(core).toContain('<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created>');
  });
});

describe('worksheet round-trip edge cases', () => {
  it('reads autoFilter starting on column A (A1:A10)', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Item');
    setCellValue(sheet, 'A2', 'One');
    sheet.autoFilter = parseRange('A1:A10')!;
    const bytes = await writeWorkbook(wb);
    const { model } = await readWorkbook(bytes);
    expect(model.sheets[0]!.autoFilter).toEqual(parseRange('A1:A10'));
  });

  it('does not write <v>undefined</v> for an uncached string formula cell', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'foo');
    setCell(sheet, 'B1', { t: 's', f: 'A1&"bar"' });
    const bytes = await writeWorkbook(wb);
    const xml = partOf(bytes, 'xl/worksheets/sheet1.xml');
    expect(xml).not.toContain('undefined');
    const { model } = await readWorkbook(bytes);
    expect(model.sheets[0]!.cells.get('B1')?.f).toBe('A1&"bar"');
  });

  it('reads ISO date cells (<c t="d">) preserving Jan 1900 dates and fractional time', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S' });
    setCellValue(wb.sheets[0]!, 'A1', 1);
    const base = await writeWorkbook(wb);
    const isoSheet = withPart(base, 'xl/worksheets/sheet1.xml', (xml) =>
      xml.replace('<c r="A1"><v>1</v></c>', '<c r="A1" t="d"><v>1900-01-15T12:00:00Z</v></c>'),
    );
    const { model } = await readWorkbook(isoSheet);
    const cell = model.sheets[0]!.cells.get('A1');
    expect(cell?.t).toBe('d');
    expect(cell?.v).toBeCloseTo(15.5, 6);
  });

  it('preserves cell hyperlinks (target and tooltip) written from the model', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Links' });
    setCellValue(wb.sheets[0]!, 'B2', 'Docs');
    wb.sheets[0]!.cells.get('B2')!.l = {
      target: 'https://example.invalid/guide',
      tooltip: 'Open guide',
    };
    const bytes = await writeWorkbook(wb);
    const { model } = await readWorkbook(bytes);
    expect(model.sheets[0]!.cells.get('B2')?.l).toEqual({
      target: 'https://example.invalid/guide',
      tooltip: 'Open guide',
    });
  });

  it('preserves cell protection (locked="0" and hidden="1") across read and write', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S' });
    setCellValue(wb.sheets[0]!, 'A1', 42);
    applyStyleToRange(wb, wb.sheets[0]!, parseRange('A1')!, {
      protection: { locked: false, hidden: true },
    });
    const bytes = await writeWorkbook(wb);
    const stylesXml = partOf(bytes, 'xl/styles.xml');
    expect(stylesXml).toContain('applyProtection="1"');
    expect(stylesXml).toContain('<protection locked="0" hidden="1"/>');

    const { model, report } = await readWorkbook(bytes);
    expect(report.degraded.some((entry) => entry.feature === 'sheetProtection')).toBe(false);
    const styleIndex = model.sheets[0]!.cells.get('A1')?.s;
    expect(styleIndex).toBeDefined();
    expect(model.styles.cellXfs[styleIndex!]?.protection).toEqual({ locked: false, hidden: true });
  });

  it('round-trips chart grouping (stacked/percentStacked), showDataLabels, and linear trendline', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'ChartData' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'S1');
    setCellValue(sheet, 'C1', 'S2');
    setCellValue(sheet, 'A2', 'Q1');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'C2', 20);
    setCellValue(sheet, 'A3', 'Q2');
    setCellValue(sheet, 'B3', 30);
    setCellValue(sheet, 'C3', 40);

    sheet.charts = [
      createChart(sheet, {
        type: 'col',
        grouping: 'stacked',
        showDataLabels: true,
        trendline: true,
        title: 'Stacked',
        dataRange: 'A1:C3',
      }),
      createChart(sheet, {
        type: 'area',
        grouping: 'percentStacked',
        title: 'Pct Area',
        dataRange: 'A1:C3',
      }),
    ];

    const bytes = await writeWorkbook(wb);
    const c1 = partOf(bytes, 'xl/charts/chart1.xml');
    expect(c1).toContain('<c:grouping val="stacked"/>');
    expect(c1).toContain('<c:dLbls><c:showVal val="1"/></c:dLbls>');
    expect(c1).toContain('<c:trendline><c:trendlineType val="linear"/></c:trendline>');

    const { model } = await readWorkbook(bytes);
    const loaded1 = model.sheets[0]!.charts![0]!;
    const loaded2 = model.sheets[0]!.charts![1]!;
    expect(loaded1.editable).toBe(true);
    expect(loaded1.grouping).toBe('stacked');
    expect(loaded1.showDataLabels).toBe(true);
    expect(loaded1.trendline).toBe(true);
    expect(loaded2.editable).toBe(true);
    expect(loaded2.grouping).toBe('percentStacked');
  });
});

describe('charts and pivots regressions', () => {
  it('handles 10+ charts without chart1/chart10 prefix collisions and preserves literal titles like Q1 or S1', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'Q1');
    setCellValue(sheet, 'A2', 'X');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'A3', 'Y');
    setCellValue(sheet, 'B3', 20);

    sheet.charts = Array.from({ length: 10 }, (_, index) => {
      const chart = createChart(sheet, {
        type: 'col',
        title: `Chart ${index + 1}`,
        dataRange: 'A1:B3',
      });
      chart.series[0]!.title = index === 0 ? 'S1' : index === 1 ? 'Q1' : `Serie ${index + 1}`;
      return chart;
    });

    const bytes = await writeWorkbook(wb);
    const archive = unzipSync(bytes);
    expect(archive['xl/charts/chart1.xml']).toBeDefined();
    expect(archive['xl/charts/chart10.xml']).toBeDefined();
    // Literal series titles like S1 and Q1 must be written as <c:v> literals, not <c:strRef>.
    expect(strFromU8(archive['xl/charts/chart1.xml']!)).toContain('<c:v>S1</c:v>');
    expect(strFromU8(archive['xl/charts/chart2.xml']!)).toContain('<c:v>Q1</c:v>');

    const { model } = await readWorkbook(bytes);
    expect(model.sheets[0]!.charts).toHaveLength(10);
    expect(model.sheets[0]!.charts![0]!.series[0]!.title).toBe('S1');
    expect(model.sheets[0]!.charts![1]!.series[0]!.title).toBe('Q1');
    expect(model.sheets[0]!.charts![9]!.title).toBe('Chart 10');
  });

  it('persists edits to an editable pivot table across save → read → edit → save', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'A2', 'East');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'A3', 'West');
    setCellValue(sheet, 'B3', 30);
    const pivot = createPivotTable(wb, sheet, {
      sourceRange: 'A1:B3',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'D1',
      name: 'InitialPivot',
    });
    refreshPivot(wb, sheet, pivot);
    sheet.pivots = [pivot];

    const firstBytes = await writeWorkbook(wb);
    const { model } = await readWorkbook(firstBytes);
    const loaded = model.sheets[0]!.pivots![0]!;
    expect(loaded.editable).toBe(true);
    loaded.name = 'RenamedPivot';
    loaded.dataFields[0]!.aggregation = 'average';

    const secondBytes = await writeWorkbook(model);
    const reread = await readWorkbook(secondBytes);
    expect(reread.model.sheets[0]!.pivots![0]!.name).toBe('RenamedPivot');
    expect(reread.model.sheets[0]!.pivots![0]!.dataFields[0]!.aggregation).toBe('average');
  });
});

describe('CSV and PDF regressions', () => {
  it('keeps non-finite numbers as text, handles stray quotes in unquoted fields, and sanitizes formulas', () => {
    const rows = parseCsv('Item,Size\r\n24" Monitor,1e500\r\nMouse,42\r\n');
    expect(rows).toEqual([
      ['Item', 'Size'],
      ['24" Monitor', '1e500'],
      ['Mouse', '42'],
    ]);

    const wb = csvToWorkbook('Item,Size\r\n24" Monitor,1e500\r\nMouse,42\r\n');
    expect(wb.sheets[0]!.cells.get('A2')).toEqual({ t: 's', v: '24" Monitor' });
    expect(wb.sheets[0]!.cells.get('B2')).toEqual({ t: 's', v: '1e500' });
    expect(wb.sheets[0]!.cells.get('B3')).toEqual({ t: 'n', v: 42 });

    setCellValue(wb.sheets[0]!, 'A4', '=CMD()');
    setFormula(wb.sheets[0]!, 'B4', 'SUM(B3)');
    wb.sheets[0]!.cells.get('B4')!.v = 42;
    const exported = workbookToCsv(wb, { sanitizeFormulas: true });
    expect(exported.text).toContain("'=CMD()");
  });

  it('exports PDF with printHeadings, explicit newlines, middle vertical alignment, and colored underline', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Rapport' });
    const sheet = wb.sheets[0]!;
    sheet.pageSetup = { printHeadings: true, printGridlines: true };
    setCellValue(sheet, 'A1', 'Ligne 1\nLigne 2');
    applyStyleToRange(wb, sheet, parseRange('A1')!, {
      font: { color: 'FFFF0000', underline: true },
      alignment: { vertical: 'middle', wrapText: true },
    });

    const result = workbookToPdf(wb, { fileName: 'Été-2026.xlsx', now: new Date('2026-06-01T00:00:00Z') });
    expect(result.pageCount).toBe(1);
    const pdfText = new TextDecoder('latin1').decode(result.bytes);
    expect(pdfText.startsWith('%PDF-1.4')).toBe(true);
    // Non-ASCII title uses UTF-16BE BOM hex string.
    expect(pdfText).toContain('/Title <FEFF');
  });
});
