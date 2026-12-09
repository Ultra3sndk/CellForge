import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  addChart,
  addConditionalFormat,
  addDrawing,
  addSparkline,
  createChart,
  createConditionalFormatRule,
  createEmptyWorkbook,
  createImage,
  createShape,
  createSparkline,
  setCellValue,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { readWorkbook, workbookToPdf, writeWorkbook } from '../src/index.js';

/** Minimal valid 1x1 JPEG bytes (SOI + APP0 + DQT + SOF0 1x1 + DHT + SOS + EOI). */
const MINIMAL_JPEG_1X1 = Uint8Array.from([
  0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0x00, 0x01, 0x01, 0x00, 0x00, 0x01,
  0x00, 0x01, 0x00, 0x00, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x01, 0x00, 0x01, 0x01, 0x01, 0x11,
  0x00, 0xff, 0xd9,
]);

describe('Palier 2 OOXML & PDF upgrades', () => {
  it('round-trips sparklines across 3 saves while leaving foreign sparklines untouched', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Spark' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A2', 5);
    setCellValue(sheet, 'B2', -2);
    setCellValue(sheet, 'C2', 12);
    addSparkline(
      sheet,
      createSparkline({
        cell: 'D2',
        dataRange: 'A2:C2',
        type: 'column',
        color: '0B6E4F',
        negativeColor: 'D14343',
      }),
    );
    addSparkline(
      sheet,
      createSparkline({
        cell: 'D3',
        dataRange: 'A2:C2',
        type: 'line',
        showMarkers: true,
      }),
    );

    let bytes = await writeWorkbook(wb);
    let model = (await readWorkbook(bytes)).model;
    bytes = await writeWorkbook(model);
    model = (await readWorkbook(bytes)).model;
    bytes = await writeWorkbook(model);
    const finalModel = (await readWorkbook(bytes)).model;

    expect(finalModel.sheets[0]?.sparklines).toHaveLength(2);
    expect(finalModel.sheets[0]?.sparklines?.[0]?.type).toBe('column');
    expect(finalModel.sheets[0]?.sparklines?.[0]?.cell).toBe('D2');
    expect(finalModel.sheets[0]?.sparklines?.[1]?.type).toBe('line');
    expect(finalModel.sheets[0]?.sparklines?.[1]?.showMarkers).toBe(true);

    // Inject an unstamped foreign x14:sparklineGroups extension and verify it is NOT lifted
    const plain = createEmptyWorkbook({ firstSheetName: 'ForeignSpk' });
    setCellValue(plain.sheets[0]!, 'A1', 1);
    const archive = unzipSync(await writeWorkbook(plain));
    const foreignExt =
      '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
      '<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup>' +
      '<x14:sparklines><x14:sparkline><xm:f>A1:C1</xm:f><xm:sqref>D1</xm:sqref></x14:sparkline></x14:sparklines>' +
      '</x14:sparklineGroup></x14:sparklineGroups></ext></extLst>';
    archive['xl/worksheets/sheet1.xml'] = strToU8(
      strFromU8(archive['xl/worksheets/sheet1.xml']!).replace('</worksheet>', `${foreignExt}</worksheet>`),
    );
    const foreignRead = (await readWorkbook(zipSync(archive))).model;
    expect(foreignRead.sheets[0]?.sparklines).toBeUndefined();
    expect(foreignRead.sheets[0]?.preservedElements.get('extLst')?.[0]).toContain('x14:sparklineGroups');
  });

  it('round-trips CellForge combo charts and axis titles/bounds/log scale', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Charts' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Month');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'C1', 'Margin');
    setCellValue(sheet, 'A2', 'Jan');
    setCellValue(sheet, 'B2', 100);
    setCellValue(sheet, 'C2', 0.25);
    setCellValue(sheet, 'A3', 'Feb');
    setCellValue(sheet, 'B3', 200);
    setCellValue(sheet, 'C3', 0.35);

    const chart = createChart(sheet, { type: 'col', title: 'Combo KPI', dataRange: 'A1:C3' });
    chart.comboSecondaryType = 'line';
    chart.series[1]!.secondaryAxis = true;
    chart.xAxisTitle = 'Period';
    chart.yAxisTitle = 'EUR';
    chart.yAxisMin = 10;
    chart.yAxisMax = 500;
    chart.yAxisLog = true;
    addChart(sheet, chart);

    const bytes = await writeWorkbook(wb);
    const back = (await readWorkbook(bytes)).model;
    const restored = back.sheets[0]?.charts?.[0];
    expect(restored?.editable).toBe(true);
    expect(restored?.type).toBe('col');
    expect(restored?.comboSecondaryType).toBe('line');
    expect(restored?.xAxisTitle).toBe('Period');
    expect(restored?.yAxisTitle).toBe('EUR');
    expect(restored?.yAxisMin).toBe(10);
    expect(restored?.yAxisMax).toBe(500);
    expect(restored?.yAxisLog).toBe(true);
    expect(restored?.series).toHaveLength(2);
    expect(restored?.series[1]?.secondaryAxis).toBe(true);
  });

  it('embeds JPEG XObjects, shapes, sparklines, and conditional data bars in PDF output', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Report' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Metric');
    setCellValue(sheet, 'B1', 40);
    setCellValue(sheet, 'C1', 80);
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, { sqref: 'B1:C1', kind: 'dataBar', dataBarColor: '638EC6' }),
    );
    addSparkline(sheet, createSparkline({ cell: 'D1', dataRange: 'B1:C1', type: 'line' }));
    addDrawing(sheet, createShape(sheet, { preset: 'ellipse', at: 'A4', fill: '4472C4', text: 'Badge' }));
    addDrawing(sheet, createImage(sheet, { data: MINIMAL_JPEG_1X1, at: 'C4', description: 'Logo' }));

    const exported = workbookToPdf(wb, { fileName: 'report.xlsx' });
    expect(exported.pageCount).toBe(1);
    const pdfText = new TextDecoder('latin1').decode(exported.bytes);
    expect(pdfText).toContain('/Subtype /Image');
    expect(pdfText).toContain('/Filter /DCTDecode');
    expect(pdfText).toContain('/XObject << /Im1');
  });
});
