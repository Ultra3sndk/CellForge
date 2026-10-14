/**
 * Page setup in a file: read from the worksheet, written back from the model,
 * and kept as it was when it cannot be lifted.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, getPrintArea, getPrintTitles, parseRange, setCellValue, setPageSetup, setPrintArea, setPrintTitles, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

const SHEET = 'xl/worksheets/sheet1.xml';

/** A workbook with one value, so the sheet has content to print. */
function plainWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'x');
  return workbook;
}

/** What Excel writes for a sheet set up to print landscape on one page wide. */
const EXCEL_PAGE_ELEMENTS =
  '<printOptions horizontalCentered="1" gridLines="1" headings="1"/>' +
  '<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
  '<pageSetup paperSize="9" scale="85" firstPageNumber="3" fitToHeight="0" orientation="landscape" ' +
  'useFirstPageNumber="1" horizontalDpi="600" verticalDpi="600" copies="2" r:id="rId1"/>' +
  '<headerFooter differentOddEven="1" differentFirst="1"><oddHeader>&amp;C&amp;A</oddHeader>' +
  '<oddFooter>&amp;LPage &amp;P / &amp;N</oddFooter><evenFooter>&amp;R&amp;P</evenFooter></headerFooter>' +
  '<rowBreaks count="2" manualBreakCount="2"><brk id="20" max="16383" man="1"/><brk id="40" max="16383" man="1"/></rowBreaks>' +
  '<colBreaks count="1" manualBreakCount="1"><brk id="4" max="1048575" man="1"/></colBreaks>';

/**
 * Puts Excel's page elements (and `fitToPage`) into a written workbook.
 *
 * @param bytes Archive to edit.
 * @param elements Elements to add after the sheet data.
 * @param sheetPr Replacement for the `sheetPr` element.
 * @returns The edited archive.
 */
function holding(bytes: Uint8Array, elements: string, sheetPr = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'): Uint8Array {
  return withPart(bytes, SHEET, (xml) => {
    const withoutPr = xml.replace(/<sheetPr[\s\S]*?(?:\/>|<\/sheetPr>)/, '');
    return withoutPr.replace('<dimension', `${sheetPr}<dimension`).replace('</worksheet>', `${elements}</worksheet>`);
  });
}

/** Position of each name in the part, in document order. */
function orderOf(xml: string, names: readonly string[]): string[] {
  return names
    .map((name) => ({ name, at: xml.search(new RegExp(`<${name}[ >/]`)) }))
    .filter((entry) => entry.at >= 0)
    .sort((a, b) => a.at - b.at)
    .map((entry) => entry.name);
}

describe('reading page setup', () => {
  it('lifts the elements Excel writes into the model', async () => {
    const { model } = await readWorkbook(holding(await writeWorkbook(plainWorkbook()), EXCEL_PAGE_ELEMENTS));
    const sheet = model.sheets[0]!;

    expect(sheet.pageSetup).toEqual({
      orientation: 'landscape',
      paperSize: 9,
      scale: 85,
      fitToPage: true,
      fitToHeight: 0,
      firstPageNumber: 3,
      margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
      printGridlines: true,
      printHeadings: true,
      centerHorizontally: true,
      headerFooter: {
        differentOddEven: true,
        differentFirst: true,
        oddHeader: '&C&A',
        oddFooter: '&LPage &P / &N',
        evenFooter: '&R&P',
      },
      rowBreaks: [20, 40],
      colBreaks: [4],
      preservedAttributes: { horizontalDpi: '600', verticalDpi: '600', copies: '2', 'r:id': 'rId1' },
    });
    for (const name of ['printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'sheetPr']) {
      expect(sheet.preservedElements.has(name)).toBe(false);
    }
  });

  it('keeps the whole group carried when one element cannot be read without remainder', async () => {
    const odd = EXCEL_PAGE_ELEMENTS.replace('left="0.5"', 'left="wide"');
    const { model } = await readWorkbook(holding(await writeWorkbook(plainWorkbook()), odd, '<sheetPr/>'));
    const sheet = model.sheets[0]!;
    expect(sheet.pageSetup).toBeUndefined();
    expect(sheet.preservedElements.get('pageMargins')).toEqual(['<pageMargins left="wide" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>']);
    expect(sheet.preservedElements.has('pageSetup')).toBe(true);

    const again = await writeWorkbook(model);
    const xml = partOf(again, SHEET);
    expect(xml).toContain('<pageMargins left="wide"');
    expect(xml).toContain('orientation="landscape"');
  });

  it('reads what openpyxl writes: empty texts stated, one extent for both kinds of break', async () => {
    const elements =
      '<headerFooter><oddHeader>&amp;CRapport</oddHeader><evenHeader /><evenFooter /><firstHeader /></headerFooter>' +
      '<rowBreaks count="1" manualBreakCount="1"><brk id="3" min="0" max="16383" man="1" /></rowBreaks>' +
      '<colBreaks count="1" manualBreakCount="1"><brk id="2" min="0" max="16383" man="1" /></colBreaks>';
    const { model } = await readWorkbook(holding(await writeWorkbook(plainWorkbook()), elements, '<sheetPr/>'));
    expect(model.sheets[0]!.pageSetup).toEqual({ headerFooter: { oddHeader: '&CRapport' }, rowBreaks: [3], colBreaks: [2] });

    const xml = partOf(await writeWorkbook(model), SHEET);
    expect(xml).toContain('<brk id="2" max="1048575" man="1"/>');
    expect(xml).not.toContain('evenHeader');
  });

  it('keeps a break the model cannot hold, and a pageSetUpPr with other attributes', async () => {
    const partial = '<rowBreaks count="1" manualBreakCount="0"><brk id="9" max="5"/></rowBreaks>';
    const { model } = await readWorkbook(holding(await writeWorkbook(plainWorkbook()), partial, '<sheetPr><pageSetUpPr fitToPage="1" other="1"/></sheetPr>'));
    const sheet = model.sheets[0]!;
    expect(sheet.pageSetup).toBeUndefined();
    expect(sheet.preservedElements.get('rowBreaks')).toEqual([partial]);
    expect(sheet.preservedElements.get('sheetPr')?.[0]).toContain('other="1"');
  });
});

describe('writing page setup', () => {
  it('writes what the model holds, in schema order, and reads it back', async () => {
    const workbook = plainWorkbook();
    const sheet = workbook.sheets[0]!;
    sheet.tabColor = 'FF0000';
    setPageSetup(sheet, {
      orientation: 'landscape',
      paperSize: 9,
      scale: 80,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      firstPageNumber: 2,
      margins: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 },
      printGridlines: true,
      centerHorizontally: true,
      headerFooter: { oddHeader: '&CTitre & <chiffres>', differentFirst: true, firstHeader: '&CPremier' },
      rowBreaks: [20],
      colBreaks: [3],
    });

    const bytes = await writeWorkbook(workbook);
    const xml = partOf(bytes, SHEET);
    expect(xml).toContain('<sheetPr><tabColor rgb="FF0000"/><pageSetUpPr fitToPage="1"/></sheetPr>');
    expect(xml).toContain('<oddHeader>&amp;CTitre &amp; &lt;chiffres&gt;</oddHeader>');
    expect(xml).toContain('<brk id="20" max="16383" man="1"/>');
    expect(xml).toContain('<brk id="3" max="1048575" man="1"/>');
    expect(orderOf(xml, ['sheetData', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks'])).toEqual([
      'sheetData',
      'printOptions',
      'pageMargins',
      'pageSetup',
      'headerFooter',
      'rowBreaks',
      'colBreaks',
    ]);

    const { model } = await readWorkbook(bytes);
    expect(model.sheets[0]!.pageSetup).toEqual(sheet.pageSetup);
    expect(model.sheets[0]!.tabColor).toBe('FF0000');
  });

  it('writes the model over a carried element instead of next to it', async () => {
    const { model } = await readWorkbook(holding(await writeWorkbook(plainWorkbook()), EXCEL_PAGE_ELEMENTS));
    setPageSetup(model.sheets[0]!, { orientation: 'portrait', margins: { left: 2, right: 2, top: 2, bottom: 2, header: 1, footer: 1 }, rowBreaks: undefined });

    const xml = partOf(await writeWorkbook(model), SHEET);
    expect(xml.match(/<pageSetup /g)).toHaveLength(1);
    expect(xml.match(/<pageMargins /g)).toHaveLength(1);
    expect(xml).toContain('orientation="portrait"');
    expect(xml).not.toContain('r:id="');
    expect(xml).toContain('<pageMargins left="2"');
    expect(xml).not.toContain('<rowBreaks');
    expect(xml).toContain('<colBreaks');
  });

  it('writes the model after what the library writes, whatever the sheet holds', async () => {
    const workbook = plainWorkbook();
    const sheet = workbook.sheets[0]!;
    sheet.merges.push(parseRange('C1:D1')!);
    setPageSetup(sheet, { orientation: 'landscape', rowBreaks: [5] });
    const xml = partOf(await writeWorkbook(workbook), SHEET);
    expect(orderOf(xml, ['sheetData', 'mergeCells', 'pageMargins', 'pageSetup', 'rowBreaks'])).toEqual([
      'sheetData',
      'mergeCells',
      'pageSetup',
      'rowBreaks',
    ]);
  });

  it('writes nothing for a sheet that has no setup', async () => {
    const xml = partOf(await writeWorkbook(plainWorkbook()), SHEET);
    expect(xml).not.toMatch(/<(printOptions|pageSetup|headerFooter|rowBreaks|colBreaks)/);
  });

  it('turns fitToPage off by dropping the flag, creating no empty sheetPr', async () => {
    const { model } = await readWorkbook(holding(await writeWorkbook(plainWorkbook()), EXCEL_PAGE_ELEMENTS));
    setPageSetup(model.sheets[0]!, { fitToPage: undefined });
    const xml = partOf(await writeWorkbook(model), SHEET);
    expect(xml).not.toContain('pageSetUpPr');
    expect(xml).not.toContain('<sheetPr></sheetPr>');
  });

  it('is stable: a second pass writes the same part', async () => {
    const first = await readWorkbook(holding(await writeWorkbook(plainWorkbook()), EXCEL_PAGE_ELEMENTS));
    const once = partOf(await writeWorkbook(first.model), SHEET);
    const second = await readWorkbook(await writeWorkbook(first.model));
    const twice = partOf(await writeWorkbook(second.model), SHEET);
    expect(twice).toBe(once);
  });
});

describe('print area and titles', () => {
  it('writes them as the defined names Excel expects, scoped to the sheet', async () => {
    const workbook = plainWorkbook();
    const sheet = workbook.sheets[0]!;
    setPrintArea(workbook, sheet, [parseRange('A1:B2')!, parseRange('D4:E5')!]);
    setPrintTitles(workbook, sheet, { rows: { start: 0, end: 0 }, columns: { start: 0, end: 1 } });

    const bytes = await writeWorkbook(workbook);
    const names = partOf(bytes, 'xl/workbook.xml');
    expect(names).toContain('<definedName name="_xlnm.Print_Area" localSheetId="0">Feuille!$A$1:$B$2,Feuille!$D$4:$E$5</definedName>');
    expect(names).toContain('<definedName name="_xlnm.Print_Titles" localSheetId="0">Feuille!$A:$B,Feuille!$1:$1</definedName>');

    const { model } = await readWorkbook(bytes);
    expect(getPrintArea(model, model.sheets[0]!)).toEqual([parseRange('A1:B2'), parseRange('D4:E5')]);
    expect(getPrintTitles(model, model.sheets[0]!)).toEqual({ rows: { start: 0, end: 0 }, columns: { start: 0, end: 1 } });
  });
});
