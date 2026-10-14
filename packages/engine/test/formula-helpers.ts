/**
 * Shared fixtures of the formula tests.
 */

import {
  createEmptyWorkbook,
  parseRange,
  setCell,
  setCellValue,
  setFormula,
  toCellKey,
  type CellKey,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import { calculateWorkbook, type Calculation } from '@cellforge/engine';

/** Fruit and quantities in A1:B6, and numbers in C1:D2. */
export function fixture(): { workbook: WorkbookModel; sheet: SheetModel } {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  const fruit: [string, number][] = [
    ['apple', 3],
    ['pear', 1],
    ['apple', 3],
    ['fig', 8],
    ['pear', 2],
    ['kiwi', 5],
  ];
  fruit.forEach(([name, quantity], index) => {
    setCellValue(sheet, `A${index + 1}`, name);
    setCellValue(sheet, `B${index + 1}`, quantity);
  });
  setCellValue(sheet, 'D1', 1);
  setCellValue(sheet, 'E1', 2);
  setCellValue(sheet, 'D2', 3);
  setCellValue(sheet, 'E2', 4);
  return { workbook, sheet };
}

/** What a formula puts on the sheet: its values as rows, wherever it spilled. */
export interface Outcome {
  rows: unknown[][];
  calculation: Calculation;
  workbook: WorkbookModel;
  sheet: SheetModel;
}

/**
 * Calculates one formula typed into `H1` of the fixture.
 *
 * @param formula Formula text.
 * @param prepare Changes to the fixture made before calculating.
 * @returns The values it produced, row by row.
 */
export function compute(formula: string, prepare?: (sheet: SheetModel, workbook: WorkbookModel) => void): Outcome {
  const { workbook, sheet } = fixture();
  prepare?.(sheet, workbook);
  setFormula(sheet, 'H1', formula);
  const calculation = calculateWorkbook(workbook);
  return { rows: valuesAt(calculation, sheet, 'H1'), calculation, workbook, sheet };
}

/**
 * Reads the values a cell and its spill hold.
 *
 * @param calculation Calculation to read.
 * @param sheet Worksheet.
 * @param anchor Cell holding the formula.
 * @returns A single row of one value, or the spilled rectangle.
 */
export function valuesAt(calculation: Calculation, sheet: SheetModel, anchor: CellKey): unknown[][] {
  const cells = calculation.cells.get(sheet.id);
  const head = cells?.get(anchor);
  if (head === undefined) throw new Error(`No computed cell at ${anchor}`);
  if (head.spill === undefined) return [[head.value]];
  const range = parseRange(head.spill)!;
  const rows: unknown[][] = [];
  for (let row = range.start.row; row <= range.end.row; row += 1) {
    const line: unknown[] = [];
    for (let col = range.start.col; col <= range.end.col; col += 1) {
      line.push(cells?.get(toCellKey({ row, col }))?.value);
    }
    rows.push(line);
  }
  return rows;
}

export { setCell, setCellValue, setFormula };
