/**
 * Conditional formatting, data validation, and sheet protection.
 *
 * The model has no representation for any of them — the interface cannot edit
 * them — so the only acceptable outcomes are "put back exactly as they were" or
 * "say so". These tests build a file that holds them, since the writer cannot
 * produce them, and hold the reader, the writer, and the report to that promise.
 */

import { describe, expect, it } from 'vitest';

import {
  addSheet,
  cloneWorkbook,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import { readWorkbook, writeWorkbook, type CompatibilityReport } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/** A conditional format as Excel writes one. */
const CONDITIONAL_FORMATTING =
  '<conditionalFormatting sqref="A1:A10"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan">' +
  '<formula>5</formula></cfRule></conditionalFormatting>';

/** A list validation as Excel writes one. */
const DATA_VALIDATION =
  '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" sqref="B1">' +
  '<formula1>"oui,non"</formula1></dataValidation></dataValidations>';

/** A sheet protection record as Excel writes one. */
const SHEET_PROTECTION = '<sheetProtection sheet="1" objects="1" scenarios="1" password="CC1A"/>';

/**
 * The differential format the conditional rule above names.
 *
 * A rule points at one by index; a file that keeps the rule without the format
 * is a broken file, not a reduced one.
 */
const DIFFERENTIAL_STYLES =
  '<dxfs count="1"><dxf><font><b/></font>' +
  '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>';

/**
 * Builds a workbook with a value and an auto-filter.
 *
 * The auto-filter matters for ordering: it is written by the library in a place
 * the schema does not declare for it, so it is the element a restored fragment
 * has to be placed against.
 *
 * @param withAutoFilter Whether the worksheet declares an auto-filter.
 * @returns A populated workbook.
 */
function plainWorkbook(withAutoFilter = false): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'titre');
  setCellValue(sheet, 'A2', 7);
  if (withAutoFilter) sheet.autoFilter = parseRange('A1:C10')!;
  return workbook;
}

/**
 * Injects preserved elements into the worksheet of a written workbook.
 *
 * @param bytes Archive to edit.
 * @param fragments Elements to add.
 * @returns The edited archive.
 */
function holding(bytes: Uint8Array, fragments: readonly string[]): Uint8Array {
  return withPart(bytes, 'xl/worksheets/sheet1.xml', (xml) =>
    xml.replace('</worksheet>', `${fragments.join('')}</worksheet>`),
  );
}

/**
 * Reads the preserved elements of the first sheet.
 *
 * @param model Workbook to read.
 * @returns Element name to fragments.
 */
function preservedOf(model: WorkbookModel): Record<string, string[]> {
  return Object.fromEntries(model.sheets[0]!.preservedElements);
}

/**
 * Lists the features a report flags as lost or reduced.
 *
 * @param report Report to read.
 * @returns One identifier per finding.
 */
function flagged(report: CompatibilityReport): string[] {
  return [...report.degraded, ...report.dropped].map((finding) => finding.feature);
}

describe('preserved worksheet elements', () => {
  it('reads conditional formatting, validation, and protection', async () => {
    const source = holding(await writeWorkbook(plainWorkbook()), [
      SHEET_PROTECTION,
      CONDITIONAL_FORMATTING,
      DATA_VALIDATION,
    ]);

    const { model } = await readWorkbook(source);

    expect(preservedOf(model)).toEqual({
      sheetProtection: [SHEET_PROTECTION],
      conditionalFormatting: [CONDITIONAL_FORMATTING],
      dataValidations: [DATA_VALIDATION],
    });
  });

  it('writes them back byte for byte', async () => {
    const source = holding(await writeWorkbook(plainWorkbook()), [
      SHEET_PROTECTION,
      CONDITIONAL_FORMATTING,
      DATA_VALIDATION,
    ]);
    const { model } = await readWorkbook(source);

    const sheet = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain(SHEET_PROTECTION);
    expect(sheet).toContain(CONDITIONAL_FORMATTING);
    expect(sheet).toContain(DATA_VALIDATION);
  });

  it('places each element where the schema declares it', async () => {
    const source = holding(await writeWorkbook(plainWorkbook(true)), [
      SHEET_PROTECTION,
      CONDITIONAL_FORMATTING,
      DATA_VALIDATION,
    ]);
    const { model } = await readWorkbook(source);

    const sheet = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');
    const data = sheet.indexOf('</sheetData>');
    const protection = sheet.indexOf('<sheetProtection');
    const filter = sheet.indexOf('<autoFilter');
    const conditional = sheet.indexOf('<conditionalFormatting');
    const validation = sheet.indexOf('<dataValidations');

    expect(data).toBeGreaterThan(-1);
    expect(protection).toBeGreaterThan(data);
    // `sheetProtection` is declared before `autoFilter`, and conditional
    // formatting and validations after it.
    expect(protection).toBeLessThan(filter);
    expect(conditional).toBeGreaterThan(filter);
    expect(validation).toBeGreaterThan(conditional);
  });

  it('keeps several conditional formats in order', async () => {
    const second =
      '<conditionalFormatting sqref="C1:C10"><cfRule type="containsText" dxfId="1" priority="2" operator="containsText">' +
      '<formula>NOT(ISERROR(SEARCH("x",C1)))</formula></cfRule></conditionalFormatting>';
    const source = holding(await writeWorkbook(plainWorkbook()), [CONDITIONAL_FORMATTING, second]);

    const { model } = await readWorkbook(source);
    expect(preservedOf(model).conditionalFormatting).toEqual([CONDITIONAL_FORMATTING, second]);

    const sheet = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');
    expect(sheet.indexOf(CONDITIONAL_FORMATTING)).toBeLessThan(sheet.indexOf(second));
  });

  it('reports them as preserved rather than as lost', async () => {
    const source = holding(await writeWorkbook(plainWorkbook()), [
      SHEET_PROTECTION,
      CONDITIONAL_FORMATTING,
      DATA_VALIDATION,
    ]);

    const { report } = await readWorkbook(source);
    const preserved = report.preserved.map((finding) => finding.feature);

    expect(preserved).toContain('conditionalFormatting');
    expect(preserved).toContain('dataValidation');
    expect(preserved).toContain('sheetProtection');
    expect(flagged(report)).not.toContain('conditionalFormatting');
    expect(flagged(report)).not.toContain('dataValidation');
    expect(flagged(report)).not.toContain('sheetProtection');
  });

  it('plans nothing for a worksheet that holds none of them', async () => {
    const { model } = await readWorkbook(await writeWorkbook(plainWorkbook()));

    expect(model.sheets[0]!.preservedElements.size).toBe(0);
    expect(model.styles.preservedElements.size).toBe(0);
  });

  it('keeps the differential format a conditional rule points at', async () => {
    const base = await writeWorkbook(plainWorkbook());
    const withStyles = withPart(base, 'xl/styles.xml', (styles) =>
      styles.replace('</styleSheet>', `${DIFFERENTIAL_STYLES}</styleSheet>`),
    );
    const source = holding(withStyles, [CONDITIONAL_FORMATTING]);

    const { model } = await readWorkbook(source);
    expect(model.styles.preservedElements.get('dxfs')).toEqual([DIFFERENTIAL_STYLES]);

    const styles = partOf(await writeWorkbook(model), 'xl/styles.xml');
    expect(styles).toContain(DIFFERENTIAL_STYLES);
    // `CT_Styles` declares `dxfs` after `cellStyles`, and a file that states it
    // anywhere else is one Excel may refuse.
    expect(styles.indexOf('<dxfs')).toBeGreaterThan(styles.indexOf('<cellStyles'));
    expect(styles.indexOf('<dxfs')).toBeLessThan(styles.indexOf('</styleSheet>'));
  });

  it('keeps the rule and its format together over three round trips', async () => {
    const base = await writeWorkbook(plainWorkbook());
    const withStyles = withPart(base, 'xl/styles.xml', (styles) =>
      styles.replace('</styleSheet>', `${DIFFERENTIAL_STYLES}</styleSheet>`),
    );
    const source = holding(withStyles, [CONDITIONAL_FORMATTING]);

    let model = (await readWorkbook(source)).model;
    for (let round = 0; round < 3; round += 1) model = (await readWorkbook(await writeWorkbook(model))).model;

    expect(preservedOf(model).conditionalFormatting).toEqual([CONDITIONAL_FORMATTING]);
    expect(model.styles.preservedElements.get('dxfs')).toEqual([DIFFERENTIAL_STYLES]);
  });

  it('survives three consecutive round trips without drift', async () => {
    const source = holding(await writeWorkbook(plainWorkbook(true)), [
      SHEET_PROTECTION,
      CONDITIONAL_FORMATTING,
      DATA_VALIDATION,
    ]);

    let model = (await readWorkbook(source)).model;
    for (let round = 0; round < 3; round += 1) model = (await readWorkbook(await writeWorkbook(model))).model;

    expect(preservedOf(model)).toEqual({
      sheetProtection: [SHEET_PROTECTION],
      conditionalFormatting: [CONDITIONAL_FORMATTING],
      dataValidations: [DATA_VALIDATION],
    });
  });

  it('leaves the cell values alone while carrying them', async () => {
    const source = holding(await writeWorkbook(plainWorkbook()), [CONDITIONAL_FORMATTING, DATA_VALIDATION]);
    const { model } = await readWorkbook(await writeWorkbook((await readWorkbook(source)).model));

    expect(model.sheets[0]!.cells.get('A1')?.v).toBe('titre');
    expect(model.sheets[0]!.cells.get('A2')?.v).toBe(7);
  });

  it('carries a clone without sharing the fragment list', async () => {
    const source = holding(await writeWorkbook(plainWorkbook()), [CONDITIONAL_FORMATTING]);
    const { model } = await readWorkbook(source);

    const clone = cloneWorkbook(model);
    clone.sheets[0]!.preservedElements.get('conditionalFormatting')!.push('<broken/>');

    expect(model.sheets[0]!.preservedElements.get('conditionalFormatting')).toEqual([CONDITIONAL_FORMATTING]);
  });
});

describe('worksheet parts the library does not carry', () => {
  it('writes the tab colour the model states', async () => {
    const workbook = plainWorkbook();
    workbook.sheets[0]!.tabColor = 'FFFF0000';

    const sheet = partOf(await writeWorkbook(workbook), 'xl/worksheets/sheet1.xml');

    expect(sheet).toContain('<sheetPr><tabColor rgb="FFFF0000"/></sheetPr>');
  });

  it('puts the tab colour where the schema declares it, before everything else', async () => {
    const workbook = plainWorkbook();
    workbook.sheets[0]!.tabColor = 'FF00FF00';

    const sheet = partOf(await writeWorkbook(workbook), 'xl/worksheets/sheet1.xml');

    // `sheetPr` is the first child `CT_Worksheet` declares, so it opens the part.
    expect(sheet.indexOf('<sheetPr>')).toBeGreaterThan(-1);
    expect(sheet.indexOf('<sheetPr>')).toBeLessThan(sheet.indexOf('<dimension'));
  });

  it('carries a tab colour through a round trip', async () => {
    const workbook = plainWorkbook();
    workbook.sheets[0]!.tabColor = 'FF0000FF';

    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.tabColor).toBe('FF0000FF');
  });

  it('keeps a nested element with its parent, not twice', async () => {
    // Excel nests an `<extLst>` inside a `<conditionalFormatting>` for data bars,
    // and the sheet states another one of its own. The extraction scans by local
    // name, so both were kept — and both were written, the nested one twice: once
    // inside its parent and once at the worksheet level. Three corpus files failed
    // on that, and this is the shape they have.
    const inside = '<conditionalFormatting sqref="E4"><cfRule type="dataBar" priority="1"/>'
      + '<extLst><ext uri="{B025F937}"><dataBar/></ext></extLst></conditionalFormatting>';
    const own = '<extLst><ext uri="{78C0D931}"><x14:conditionalFormattings/></ext></extLst>';
    const source = holding(await writeWorkbook(plainWorkbook()), [inside, own]);

    const { model } = await readWorkbook(source);
    const sheet = model.sheets[0]!;

    expect(sheet.preservedElements.get('conditionalFormatting')).toEqual([inside]);
    // The sheet's own list keeps only the element the sheet states: the nested one
    // travels inside its parent.
    expect(sheet.preservedElements.get('extLst')).toEqual([own]);

    const written = partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml');
    expect(written.match(/<extLst>/g)).toHaveLength(2);
  });

  it('keeps a tab colour the model cannot hold', async () => {
    // A theme index has no hexadecimal value in the file, so the model holds no
    // tab colour for that sheet — and the writer used to read that silence as
    // « no colour » and delete the file's `<tabColor>`. A coloured tab came back
    // uncoloured, which the corpus harness found on three of its files.
    const source = withPart(await writeWorkbook(plainWorkbook()), 'xl/worksheets/sheet1.xml', (xml) =>
      // Where the schema declares it: `sheetPr` opens the worksheet.
      xml.replace(/(<worksheet\b[^>]*>)/, '$1<sheetPr codeName="Feuille"><tabColor theme="9"/></sheetPr>'),
    );

    const { model } = await readWorkbook(source);
    const sheet = model.sheets[0]!;

    // The element is not a model field here, so it travels as a kept fragment.
    expect(sheet.preservedElements.get('sheetPr')).toEqual(['<sheetPr codeName="Feuille"><tabColor theme="9"/></sheetPr>']);
    expect(partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml')).toContain('<tabColor theme="9"/>');
  });

  it('keeps the tab colour of each sheet apart', async () => {
    const workbook = plainWorkbook();
    const second = addSheet(workbook, 'Seconde');
    workbook.sheets[0]!.tabColor = 'FF111111';
    second.tabColor = 'FF222222';

    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.tabColor).toBe('FF111111');
    expect(model.sheets[1]!.tabColor).toBe('FF222222');
  });

  it('carries an auto-filter through a round trip', async () => {
    // The reader always understood `!autofilter`; the writer never wrote it, so
    // this is a regression guard for a loss that was entirely silent.
    const { model } = await readWorkbook(await writeWorkbook(plainWorkbook(true)));

    expect(model.sheets[0]!.autoFilter).toEqual({ start: { row: 0, col: 0 }, end: { row: 9, col: 2 } });
  });

  it('writes no sheet properties when the sheet states neither', async () => {
    const sheet = partOf(await writeWorkbook(plainWorkbook()), 'xl/worksheets/sheet1.xml');

    expect(sheet).not.toContain('<sheetPr');
  });

  it('survives three consecutive round trips with both', async () => {
    const workbook = plainWorkbook(true);
    workbook.sheets[0]!.tabColor = 'FFABCDEF';

    let model = (await readWorkbook(await writeWorkbook(workbook))).model;
    for (let round = 0; round < 3; round += 1) model = (await readWorkbook(await writeWorkbook(model))).model;

    expect(model.sheets[0]!.tabColor).toBe('FFABCDEF');
    expect(model.sheets[0]!.autoFilter).toEqual({ start: { row: 0, col: 0 }, end: { row: 9, col: 2 } });
  });
});
