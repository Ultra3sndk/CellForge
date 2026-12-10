/**
 * Regression tests for real-world Microsoft Excel OOXML parity fixes discovered
 * during the 54-workbook iCloud Excel benchmark.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  applyStyleToRange,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
} from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

function mutatePart(bytes: Uint8Array, partName: string, mutate: (xml: string) => string): Uint8Array {
  const archive = unzipSync(bytes);
  const part = archive[partName];
  if (part === undefined) throw new Error(`Missing part: ${partName}`);
  archive[partName] = strToU8(mutate(strFromU8(part)));
  return zipSync(archive);
}

function readPart(bytes: Uint8Array, partName: string): string {
  const part = unzipSync(bytes)[partName];
  if (part === undefined) throw new Error(`Missing part: ${partName}`);
  return strFromU8(part);
}

describe('Real-world Microsoft Excel OOXML parity regressions', () => {
  it('preserves cached formula strings carrying <v xml:space="preserve">', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', '  Astreinte Nuit  ');
    sheet.cells.set('A2', { t: 's', f: 'A1', v: '  Astreinte Nuit  ' });

    const base = await writeWorkbook(wb);
    const excelXml = mutatePart(base, 'xl/worksheets/sheet1.xml', (xml) =>
      xml.replace('<v>  Astreinte Nuit  </v>', '<v xml:space="preserve">  Astreinte Nuit  </v>'),
    );

    const { model } = await readWorkbook(excelXml);
    expect(model.sheets[0]!.cells.get('A2')?.v).toBe('  Astreinte Nuit  ');

    const rewritten = await writeWorkbook(model);
    const { model: back } = await readWorkbook(rewritten);
    expect(back.sheets[0]!.cells.get('A2')?.v).toBe('  Astreinte Nuit  ');
  });

  it('treats empty <v></v> on formula cells as uncached instead of NaN', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Calc' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    sheet.cells.set('B1', { t: 'n', f: 'A1*2' });

    const base = await writeWorkbook(wb);
    const withEmptyV = mutatePart(base, 'xl/worksheets/sheet1.xml', (xml) =>
      xml.replace('<f>A1*2</f>', '<f>A1*2</f><v></v>'),
    );

    const { model } = await readWorkbook(withEmptyV);
    const b1 = model.sheets[0]!.cells.get('B1');
    expect(b1?.f).toBe('A1*2');
    expect(b1?.v).toBeUndefined();

    const rewritten = await writeWorkbook(model);
    expect(readPart(rewritten, 'xl/worksheets/sheet1.xml')).not.toContain('NaN');
  });

  it('preserves frozenSplit panes and scrolled frozen topLeftCell', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Split' });
    wb.sheets[0]!.panes = { frozenRows: 5, frozenCols: 1 };
    setCellValue(wb.sheets[0]!, 'A1', 'Header');

    const base = await writeWorkbook(wb);
    const frozenSplit = mutatePart(base, 'xl/worksheets/sheet1.xml', (xml) =>
      xml.replace(
        /<pane\b[^>]*\/>/,
        '<pane xSplit="1" ySplit="5" topLeftCell="S92" activePane="bottomRight" state="frozenSplit"/>',
      ),
    );

    const { model } = await readWorkbook(frozenSplit);
    expect(model.sheets[0]!.panes).toEqual({
      frozenRows: 5,
      frozenCols: 1,
      topLeftCell: 'S92',
      activePane: 'bottomRight',
      state: 'frozenSplit',
    });

    const rewritten = await writeWorkbook(model);
    const sheetXml = readPart(rewritten, 'xl/worksheets/sheet1.xml');
    expect(sheetXml).toContain('state="frozenSplit"');
    expect(sheetXml).toContain('topLeftCell="S92"');
  });

  it('does not duplicate multi-cell range hyperlinks into per-cell entries', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Links' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'E35', 'guide');
    setCellValue(sheet, 'F35', '');
    setCellValue(sheet, 'G35', '');

    const base = await writeWorkbook(wb);
    const archive = unzipSync(base);
    const sXml = strFromU8(archive['xl/worksheets/sheet1.xml']!);
    archive['xl/worksheets/sheet1.xml'] = strToU8(
      sXml
        .replace(
          '<worksheet ',
          '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',
        )
        .replace('</worksheet>', '<hyperlinks><hyperlink ref="E35:G35" r:id="rId1" display="guide"/></hyperlinks></worksheet>'),
    );
    archive['xl/worksheets/_rels/sheet1.xml.rels'] = strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/guide" TargetMode="External"/>' +
        '</Relationships>',
    );

    const { model } = await readWorkbook(zipSync(archive));
    const rewritten = await writeWorkbook(model);
    const outXml = readPart(rewritten, 'xl/worksheets/sheet1.xml');
    const hyperlinkTags = outXml.match(/<hyperlink\b/g) ?? [];
    expect(hyperlinkTags).toHaveLength(1);
    expect(outXml).toContain('ref="E35:G35"');
  });

  it('resolves indexed 65/80/81 system colours and rich-text indexed/theme colours without false degradations', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Colors' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Hello world');
    applyStyleToRange(wb, sheet, parseRange('A1')!, { font: { underline: true } });

    const base = await writeWorkbook(wb);
    const withSysAndRich = mutatePart(
      mutatePart(base, 'xl/styles.xml', (xml) =>
        xml.replace('<color rgb="FF000000"/>', '<color indexed="81"/>'),
      ),
      'xl/sharedStrings.xml',
      (xml) =>
        xml.replace(
          /<si><t[^>]*>Hello world<\/t><\/si>/,
          '<si><r><rPr><b/><sz val="12"/><color indexed="10"/><rFont val="Arial"/><family val="2"/></rPr><t xml:space="preserve">Hello </t></r>' +
            '<r><rPr><color theme="4" tint="0.4"/><scheme val="minor"/></rPr><t>world</t></r></si>',
        ),
    );

    const { model, report } = await readWorkbook(withSysAndRich);
    const degraded = report.degraded.map((f) => f.feature);
    expect(degraded).not.toContain('themeColors');
    expect(degraded).not.toContain('richText');
    expect(model.sheets[0]!.cells.get('A1')?.richText).toEqual([
      { text: 'Hello ', bold: true, fontSize: 12, color: '#FF0000', fontName: 'Arial' },
      { text: 'world', color: '#8FAADC' },
    ]);
  });

  it('preserves non-Calibri workbook default font[0] alongside explicit Calibri cells', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Fonts' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Explicit Calibri');
    applyStyleToRange(wb, sheet, parseRange('A1')!, { font: { name: 'Georgia', size: 12 } });
    applyStyleToRange(wb, sheet, parseRange('B1')!, { border: { top: { style: 'thin' } } });

    const base = await writeWorkbook(wb);
    // Simulate an Excel workbook whose Normal font[0] is Arial 10 while A1 explicitly uses Calibri 11.
    const withArialDefault = mutatePart(base, 'xl/styles.xml', (xml) =>
      xml
        .replace(
          /<fonts[^>]*><font>[\s\S]*?<\/font>/,
          (match) => match.replace(/<font>[\s\S]*?<\/font>/, '<font><sz val="10"/><name val="Arial"/></font>'),
        )
        .replace('<sz val="12"/>', '<sz val="11"/>')
        .replace('<name val="Georgia"/>', '<name val="Calibri"/>'),
    );

    const { model } = await readWorkbook(withArialDefault);
    expect(model.styles.preservedElements.get('defaultFont')?.[0]).toContain('Arial');

    const rewritten = await writeWorkbook(model);
    const outStyles = readPart(rewritten, 'xl/styles.xml');
    const firstFont = /<fonts[^>]*>(<font>[\s\S]*?<\/font>)/.exec(outStyles)?.[1] ?? '';
    expect(firstFont).toContain('Arial');
    expect(firstFont).toContain('val="10"');
    expect(outStyles).toContain('Calibri');

    const { model: back } = await readWorkbook(rewritten);
    expect(back.styles.cellXfs[back.sheets[0]!.cells.get('A1')?.s ?? 0]?.font?.name).toBe('Calibri');
    expect(back.styles.preservedElements.get('defaultFont')?.[0]).toContain('Arial');
  });
});
