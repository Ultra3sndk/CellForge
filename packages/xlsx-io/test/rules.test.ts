import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
import {
  addConditionalFormat,
  addDataValidation,
  createConditionalFormatRule,
  createDataValidation,
  createEmptyWorkbook,
  setCellValue,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { readWorkbook, writeWorkbook } from '../src/index.js';

describe('OOXML round-trip for conditional formatting and data validation', () => {
  it('survives 3 consecutive save/read passes without duplicating dxfs or losing rules', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Rules' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Status');
    setCellValue(sheet, 'B1', 'Score');
    setCellValue(sheet, 'A2', 'OK');
    setCellValue(sheet, 'B2', 85);
    setCellValue(sheet, 'B3', 42);

    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B10',
        kind: 'cellIs',
        operator: 'greaterThan',
        formula1: '50',
        style: { fillColor: 'D9EAD3', fontColor: '1E4620', bold: true },
      }),
    );
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B10',
        kind: 'dataBar',
        dataBarColor: '638EC6',
      }),
    );
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, {
        sqref: 'B2:B10',
        kind: 'colorScale',
        colorScaleColors: ['F8696B', 'FFEB84', '63BE7B'],
      }),
    );
    addDataValidation(
      sheet,
      createDataValidation({
        sqref: 'A2:A10',
        type: 'list',
        formula1: '"OK,KO,En cours"',
        showDropDown: true,
        promptTitle: 'Statut',
        prompt: 'Choisir une option',
        errorTitle: 'Invalide',
        error: 'Valeur non autorisee',
      }),
    );
    addDataValidation(
      sheet,
      createDataValidation({
        sqref: 'B2:B10',
        type: 'whole',
        operator: 'between',
        formula1: '0',
        formula2: '100',
        allowBlank: false,
      }),
    );

    let bytes = await writeWorkbook(wb);
    let current = (await readWorkbook(bytes)).model;
    bytes = await writeWorkbook(current);
    current = (await readWorkbook(bytes)).model;
    bytes = await writeWorkbook(current);
    const finalModel = (await readWorkbook(bytes)).model;

    const finalSheet = finalModel.sheets[0]!;
    expect(finalSheet.conditionalFormats).toHaveLength(3);
    expect(finalSheet.conditionalFormats?.[0]?.kind).toBe('cellIs');
    expect(finalSheet.conditionalFormats?.[0]?.operator).toBe('greaterThan');
    expect(finalSheet.conditionalFormats?.[0]?.style?.fillColor).toBe('D9EAD3');
    expect(finalSheet.conditionalFormats?.[0]?.style?.bold).toBe(true);
    expect(finalSheet.conditionalFormats?.[1]?.kind).toBe('dataBar');
    expect(finalSheet.conditionalFormats?.[1]?.dataBarColor).toBe('638EC6');
    expect(finalSheet.conditionalFormats?.[2]?.kind).toBe('colorScale');
    expect(finalSheet.conditionalFormats?.[2]?.colorScaleColors).toEqual(['F8696B', 'FFEB84', '63BE7B']);

    expect(finalSheet.dataValidations).toHaveLength(2);
    expect(finalSheet.dataValidations?.[0]?.type).toBe('list');
    expect(finalSheet.dataValidations?.[0]?.formula1).toBe('"OK,KO,En cours"');
    expect(finalSheet.dataValidations?.[0]?.showDropDown).toBe(true);
    expect(finalSheet.dataValidations?.[0]?.promptTitle).toBe('Statut');
    expect(finalSheet.dataValidations?.[1]?.type).toBe('whole');
    expect(finalSheet.dataValidations?.[1]?.allowBlank).toBe(false);

    // Ensure dxfs count did not grow across 3 round-trips
    const stylesXml = strFromU8(unzipSync(bytes)['xl/styles.xml']!);
    const dxfMatches = stylesXml.match(/<dxf\b/g) ?? [];
    expect(dxfMatches).toHaveLength(1);
  });

  it('never lifts or corrupts unstamped foreign conditionalFormatting or dataValidations', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Foreign' });
    setCellValue(wb.sheets[0]!, 'A1', 10);
    const baseBytes = await writeWorkbook(wb);

    // Inject unstamped Excel conditionalFormatting & dataValidations directly into sheet1.xml
    const archive = unzipSync(baseBytes);
    const sheetXml = strFromU8(archive['xl/worksheets/sheet1.xml']!);
    const foreignCf = '<conditionalFormatting sqref="A1:A5"><cfRule type="cellIs" operator="greaterThan" priority="1"><formula>5</formula></cfRule></conditionalFormatting>';
    const foreignDv = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="B1:B5"><formula1>"X,Y"</formula1></dataValidation></dataValidations>';
    archive['xl/worksheets/sheet1.xml'] = strToU8(
      sheetXml.replace('</worksheet>', `${foreignCf}${foreignDv}</worksheet>`),
    );
    const foreignBytes = zipSync(archive);

    const { model } = await readWorkbook(foreignBytes);
    // Foreign rules MUST NOT be lifted into editable model arrays (stamping invariant)
    expect(model.sheets[0]!.conditionalFormats).toBeUndefined();
    expect(model.sheets[0]!.dataValidations).toBeUndefined();
    expect(model.sheets[0]!.preservedElements.get('conditionalFormatting')?.[0]).toContain('sqref="A1:A5"');
    expect(model.sheets[0]!.preservedElements.get('dataValidations')?.[0]).toContain('sqref="B1:B5"');

    // Re-saving preserves foreign XML verbatim
    const resaved = await writeWorkbook(model);
    const resavedSheetXml = strFromU8(unzipSync(resaved)['xl/worksheets/sheet1.xml']!);
    expect(resavedSheetXml).toContain(foreignCf);
    expect(resavedSheetXml).toContain(foreignDv);
  });
});
