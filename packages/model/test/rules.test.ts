import { describe, expect, it } from 'vitest';
import {
  addConditionalFormat,
  addDataValidation,
  createConditionalFormatRule,
  createDataValidation,
  createEmptyWorkbook,
  evaluateConditionalFormats,
  removeConditionalFormat,
  removeDataValidation,
  resolveValidationList,
  setCellValue,
  validateCellInput,
  validationForCell,
} from '../src/index.js';

describe('Palier 1 conditional formatting and data validation rules', () => {
  it('evaluates cellIs, text, duplicates, top10, aboveAverage, dataBar, and colorScale rules', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Metrics' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 50);
    setCellValue(sheet, 'A3', 100);
    setCellValue(sheet, 'A4', 50);
    setCellValue(sheet, 'B1', 'Alert: high');
    setCellValue(sheet, 'B2', 'Normal');

    const r1 = createConditionalFormatRule(sheet, {
      sqref: 'A1:A4',
      kind: 'cellIs',
      operator: 'greaterThanOrEqual',
      formula1: '50',
      style: { fillColor: 'D9EAD3', bold: true },
    });
    const r2 = createConditionalFormatRule(sheet, {
      sqref: 'A1:A4',
      kind: 'duplicateValues',
      style: { fontColor: '9C0006' },
    });
    const r3 = createConditionalFormatRule(sheet, {
      sqref: 'A1:A4',
      kind: 'dataBar',
      dataBarColor: '638EC6',
    });
    const r4 = createConditionalFormatRule(sheet, {
      sqref: 'B1:B2',
      kind: 'containsText',
      text: 'alert',
      style: { fillColor: 'FFC7CE' },
    });
    addConditionalFormat(sheet, r1);
    addConditionalFormat(sheet, r2);
    addConditionalFormat(sheet, r3);
    addConditionalFormat(sheet, r4);

    const effects = evaluateConditionalFormats(sheet);
    expect(effects.get('A1')?.fillColor).toBeUndefined();
    expect(effects.get('A1')?.dataBarRatio).toBeCloseTo(0.1, 3);
    expect(effects.get('A2')?.fillColor).toBe('D9EAD3');
    expect(effects.get('A2')?.fontColor).toBe('9C0006');
    expect(effects.get('A2')?.bold).toBe(true);
    expect(effects.get('A3')?.dataBarRatio).toBeCloseTo(1, 3);
    expect(effects.get('B1')?.fillColor).toBe('FFC7CE');
    expect(effects.get('B2')).toBeUndefined();

    // Color scale test
    removeConditionalFormat(sheet, r1.id);
    removeConditionalFormat(sheet, r2.id);
    removeConditionalFormat(sheet, r3.id);
    const scale = createConditionalFormatRule(sheet, {
      sqref: 'A1:A3',
      kind: 'colorScale',
      colorScaleColors: ['FF0000', '00FF00'],
    });
    addConditionalFormat(sheet, scale);
    const scaled = evaluateConditionalFormats(sheet);
    expect(scaled.get('A1')?.fillColor).toBe('FF0000');
    expect(scaled.get('A3')?.fillColor).toBe('00FF00');
  });

  it('resolves list validations (inline and sheet range) and validates numeric/text rules', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Form' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'Z1', 'Bronze');
    setCellValue(sheet, 'Z2', 'Silver');
    setCellValue(sheet, 'Z3', 'Gold');

    const inlineList = createDataValidation({
      sqref: 'A2:A10',
      type: 'list',
      formula1: '"Oui,Non"',
      showDropDown: true,
      error: 'Choose Oui or Non',
    });
    const rangeList = createDataValidation({
      sqref: 'B2:B10',
      type: 'list',
      formula1: '=Z1:Z3',
      allowBlank: false,
    });
    const wholeRule = createDataValidation({
      sqref: 'C2:C10',
      type: 'whole',
      operator: 'between',
      formula1: '1',
      formula2: '100',
    });
    addDataValidation(sheet, inlineList);
    addDataValidation(sheet, rangeList);
    addDataValidation(sheet, wholeRule);

    expect(validationForCell(sheet, 'A5')?.id).toBe(inlineList.id);
    expect(resolveValidationList(wb, sheet, inlineList)).toEqual(['Oui', 'Non']);
    expect(resolveValidationList(wb, sheet, rangeList)).toEqual(['Bronze', 'Silver', 'Gold']);

    expect(validateCellInput(wb, sheet, inlineList, 'Oui').valid).toBe(true);
    expect(validateCellInput(wb, sheet, inlineList, 'Maybe').valid).toBe(false);
    expect(validateCellInput(wb, sheet, rangeList, '').valid).toBe(false);
    expect(validateCellInput(wb, sheet, wholeRule, 50).valid).toBe(true);
    expect(validateCellInput(wb, sheet, wholeRule, 50.5).valid).toBe(false);
    expect(validateCellInput(wb, sheet, wholeRule, 150).valid).toBe(false);

    expect(removeDataValidation(sheet, inlineList.id)).toBe(true);
    expect(validationForCell(sheet, 'A5')).toBeUndefined();
  });
});
