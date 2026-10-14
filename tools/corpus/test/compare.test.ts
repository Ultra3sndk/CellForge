/**
 * The comparison the corpus harness rests on.
 *
 * A harness that cannot see a difference is worse than no harness: it certifies
 * files nobody checked. Each test below breaks exactly one thing in a copy of a
 * workbook and requires the comparison to name it, so that a corpus run reporting
 * "no difference" means something.
 */

import {
  applyStyleToRange,
  addDrawing,
  cloneWorkbook,
  createEmptyWorkbook,
  createImage,
  parseRange,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { compareWorkbooks } from '../compare.js';

/**
 * Builds a workbook with a value, a style, and a structure to break.
 *
 * @returns A workbook that every mutation below can be applied to.
 */
function baseWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'titre');
  setCellValue(sheet, 'A2', 1250.5);
  sheet.merges.push(parseRange('C1:D1')!);
  sheet.colWidths.set(2, 14);
  sheet.rowHeights.set(4, 22);
  sheet.hiddenRows.add(6);
  sheet.rowLevels.set(2, 1);
  sheet.colLevels.set(1, 2);
  sheet.tabColor = 'FF00B0F0';
  sheet.autoFilter = parseRange('A1:C9')!;
  applyStyleToRange(workbook, sheet, parseRange('A2')!, {
    font: { bold: true },
    fill: { pattern: 'darkGray', fgColor: 'FF808080' },
    border: { top: { style: 'dashed' } },
  });
  sheet.preservedElements.set('dataValidations', ['<dataValidations count="0"/>']);
  workbook.preservedParts.set('xl/charts/chart1.xml', new Uint8Array([1, 2, 3]));
  workbook.preservedContentTypes = '<Types/>';
  workbook.definedNames.push({ name: 'Zone', refersTo: 'Feuille!$A$1' });
  return workbook;
}

/**
 * Mutates a copy of the base workbook.
 *
 * @param mutate Change to apply to the copy.
 * @returns The differences between the base workbook and the copy.
 */
function differencesAfter(mutate: (workbook: WorkbookModel) => void): string[] {
  const original = baseWorkbook();
  const copy = cloneWorkbook(original);
  mutate(copy);
  return compareWorkbooks(original, copy).map((difference) => `${difference.where}: ${difference.detail}`);
}

describe('comparing two workbooks', () => {
  it('finds nothing when nothing changed', () => {
    expect(compareWorkbooks(baseWorkbook(), cloneWorkbook(baseWorkbook()))).toEqual([]);
  });

  it('sees a changed value', () => {
    const found = differencesAfter((workbook) => setCellValue(workbook.sheets[0]!, 'A2', 1250.6));
    expect(found.some((line) => line.includes('value 1250.5 became 1250.6'))).toBe(true);
  });

  it('tolerates the float noise a text round trip can introduce', () => {
    const found = differencesAfter((workbook) => {
      // The value alone: `setCellValue` would replace the whole record, and the
      // point here is that a value differing in the twelfth decimal is not a
      // difference, not that a style was dropped.
      const cell = workbook.sheets[0]!.cells.get('A2')!;
      cell.v = 1250.5 + 1e-12;
    });
    expect(found).toEqual([]);
  });

  it('sees a changed type', () => {
    const found = differencesAfter((workbook) => setCellValue(workbook.sheets[0]!, 'A2', '1250.5'));
    expect(found.some((line) => line.includes('type n became s'))).toBe(true);
  });

  it('sees a removed cell', () => {
    const found = differencesAfter((workbook) => workbook.sheets[0]!.cells.delete('A1'));
    expect(found.some((line) => line.includes('Feuille!A1'))).toBe(true);
  });

  it('sees a changed formula', () => {
    const found = differencesAfter((workbook) => {
      const cell = workbook.sheets[0]!.cells.get('A2')!;
      cell.f = 'SUM(B1:B2)';
    });
    expect(found.some((line) => line.includes('formula absent became "SUM(B1:B2)"'))).toBe(true);
  });

  it('sees a changed resolved style', () => {
    const found = differencesAfter((workbook) => {
      applyStyleToRange(workbook, workbook.sheets[0]!, parseRange('A2')!, { font: { bold: false } });
    });
    expect(found.some((line) => line.includes('style '))).toBe(true);
  });

  it('sees a changed merge', () => {
    const found = differencesAfter((workbook) => {
      workbook.sheets[0]!.merges = [];
    });
    expect(found.some((line) => line.includes('(merges)'))).toBe(true);
  });

  it('sees a changed column width', () => {
    const found = differencesAfter((workbook) => workbook.sheets[0]!.colWidths.delete(2));
    expect(found.some((line) => line.includes('(colWidths)'))).toBe(true);
  });

  it('sees a changed row height, hidden flag, and grouping', () => {
    expect(differencesAfter((workbook) => workbook.sheets[0]!.rowHeights.delete(4))).toContainEqual(
      expect.stringContaining('(rowHeights)'),
    );
    expect(differencesAfter((workbook) => workbook.sheets[0]!.hiddenRows.delete(6))).toContainEqual(
      expect.stringContaining('(hiddenRows)'),
    );
    expect(differencesAfter((workbook) => workbook.sheets[0]!.rowLevels.delete(2))).toContainEqual(
      expect.stringContaining('(rowLevels)'),
    );
    expect(differencesAfter((workbook) => workbook.sheets[0]!.colLevels.delete(1))).toContainEqual(
      expect.stringContaining('(colLevels)'),
    );
  });

  it('sees a changed filter, tab colour, and pane', () => {
    expect(differencesAfter((workbook) => delete workbook.sheets[0]!.autoFilter)).toContainEqual(
      expect.stringContaining('(autoFilter)'),
    );
    expect(differencesAfter((workbook) => delete workbook.sheets[0]!.tabColor)).toContainEqual(
      expect.stringContaining('(tabColor)'),
    );
    expect(differencesAfter((workbook) => {
      workbook.sheets[0]!.panes = { frozenRows: 2, frozenCols: 0 };
    })).toContainEqual(expect.stringContaining('(panes)'));
  });

  it('sees a dropped element kept verbatim', () => {
    const found = differencesAfter((workbook) => workbook.sheets[0]!.preservedElements.clear());
    expect(found.some((line) => line.includes('(preservedElements)'))).toBe(true);
  });

  it('sees a dropped archive part, and a rewritten one', () => {
    expect(differencesAfter((workbook) => workbook.preservedParts.clear())).toContainEqual(
      expect.stringContaining('(preservedParts)'),
    );
    expect(
      differencesAfter((workbook) => workbook.preservedParts.set('xl/charts/chart1.xml', new Uint8Array([9]))),
    ).toContainEqual(expect.stringContaining('(preservedParts)'));
  });

  it('sees a changed defined name, property, or sheet name', () => {
    expect(differencesAfter((workbook) => {
      workbook.definedNames = [];
    })).toContainEqual(expect.stringContaining('(definedNames)'));
    expect(differencesAfter((workbook) => {
      workbook.props = { title: 'autre' };
    })).toContainEqual(expect.stringContaining('(props)'));
    expect(differencesAfter((workbook) => {
      workbook.sheets[0]!.name = 'Autre';
    })).toContainEqual(expect.stringContaining('name Feuille became Autre'));
  });

  it('sees a sheet that disappeared', () => {
    expect(differencesAfter((workbook) => {
      workbook.sheets = [];
    })).toContainEqual(expect.stringContaining('1 sheets became 0'));
  });
});

describe('comparing pictures', () => {
  const header = (width: number): Uint8Array => {
    const data = new Uint8Array(40);
    data.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52]);
    new DataView(data.buffer).setUint32(16, width);
    new DataView(data.buffer).setUint32(20, 10);
    return data;
  };

  it('sees a picture whose bytes changed even though its format and size did not', () => {
    const left = baseWorkbook();
    addDrawing(left.sheets[0]!, createImage(left.sheets[0]!, { data: header(10), at: 'A1' }));
    const right = cloneWorkbook(left);
    expect(compareWorkbooks(left, right)).toEqual([]);

    const changed = header(10);
    changed[35] = 7;
    right.sheets[0]!.drawings![0]!.image = { format: 'png', data: changed };
    expect(compareWorkbooks(left, right).map((difference) => difference.where)).toContainEqual(expect.stringContaining('drawings'));
  });
});
