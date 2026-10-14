/**
 * Every axis of a cell style, through the grid.
 *
 * The file layer has its own tests, and it carries whatever the model holds. The
 * grid sits between the model and that layer, rebuilding the document from a
 * snapshot of what it can show — and Univer can show less than the model carries.
 * A style property this conversion forgets is therefore lost by the most ordinary
 * action there is: open a file, type in a cell that carries it, save.
 *
 * Two rules are pinned here. What Univer can express travels in both directions.
 * What it cannot is kept from the model's own record when the grid reports the
 * style it was given — and that rule must not freeze the formatting either: a
 * style the user really changed wins.
 */

import { LocaleType, type ICellData, type IWorkbookData } from '@univerjs/core';
import {
  createEmptyWorkbook,
  internStyle,
  resolveStyle,
  setCellValue,
  type CellStyleModel,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { fromUniverWorkbook, toUniverStyle, toUniverWorkbook } from '../src/univer-adapter.js';

/**
 * Mounts a workbook holding one styled cell in a snapshot.
 *
 * @param style Style of cell `A1`.
 * @returns The workbook and the snapshot the grid would hold.
 */
function mounted(style: CellStyleModel): { workbook: WorkbookModel; snapshot: IWorkbookData; sheetId: string } {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'valeur');
  sheet.cells.get('A1')!.s = internStyle(workbook.styles, style);
  const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;
  return { workbook, snapshot, sheetId: sheet.id };
}

/**
 * Reads the cell of a snapshot, since every test edits it.
 *
 * @param snapshot Snapshot to read.
 * @param sheetId Sheet holding the cell.
 * @returns The cell record.
 */
function cellOf(snapshot: IWorkbookData, sheetId: string): ICellData {
  return snapshot.sheets[sheetId]!.cellData![0]![0]!;
}

/**
 * Reads the style cell `A1` ends up with after the grid gave the document back.
 *
 * @param style Style before the grid.
 * @param edit Change the grid made, standing in for what a user does.
 * @returns The resolved style that came back.
 */
function styleAfterTheGrid(style: CellStyleModel, edit: (cell: ICellData) => void = () => undefined): CellStyleModel {
  const { workbook, snapshot, sheetId } = mounted(style);
  edit(cellOf(snapshot, sheetId));
  const back = fromUniverWorkbook(snapshot, { previous: workbook });
  const sheet = back.sheets[0]!;
  return resolveStyle(back, sheet.cells.get('A1')?.s);
}

describe('what the grid is shown', () => {
  it('names the diagonal edges the way the grid does', () => {
    // The other direction of the same rule, and the one a user sees: a model can
    // keep a diagonal without the grid ever drawing one, because the style that
    // was not sent is also the style that never moved — which is why the
    // conversion is asserted on what the grid is handed rather than only on what
    // comes back.
    const shown = toUniverStyle({
      border: { diagonal: { style: 'thin', color: 'FF00FF00' }, diagonalUp: true, diagonalDown: true },
    });

    expect(shown?.bd?.tl_br).toMatchObject({ s: 1 });
    expect(shown?.bd?.bl_tr).toMatchObject({ s: 1 });
  });

  it('states shrink to fit and a rotation the two sides encode the same way', () => {
    expect(toUniverStyle({ alignment: { shrinkToFit: true } })?.stf).toBe(1);
    expect(toUniverStyle({ alignment: { textRotation: 45 } })?.tr).toEqual({ a: 45 });
    expect(toUniverStyle({ alignment: { textRotation: 255 } })?.tr).toEqual({ a: 0, v: 1 });
    // What the two sides do not encode the same way is not guessed at, and is kept
    // by the model instead.
    expect(toUniverStyle({ alignment: { textRotation: 135 } })?.tr).toBeUndefined();
  });
});

describe('what the grid can show travels both ways', () => {
  it('carries the font, the number format, and the plain sides of a border', () => {
    const style: CellStyleModel = {
      font: { name: 'Arial', size: 14, bold: true, italic: true, underline: true, strike: true, color: 'FF123456' },
      border: { top: { style: 'dashed', color: 'FF111111' }, left: { style: 'thick', color: 'FF444444' } },
      numFmt: '#,##0.00',
    };

    expect(styleAfterTheGrid(style)).toMatchObject(style);
  });

  it('carries a diagonal border and the direction it runs in', () => {
    // Univer names the direction in the edge (`tl_br`, `bl_tr`); Excel puts it in
    // a flag beside the edge. Reading one as the other is what stops a diagonal
    // from disappearing the first time someone types in the cell.
    const style: CellStyleModel = {
      border: { diagonal: { style: 'thin', color: 'FF00FF00' }, diagonalUp: true, diagonalDown: true },
    };
    const back = styleAfterTheGrid(style);

    expect(back.border?.diagonal).toMatchObject({ style: 'thin', color: 'FF00FF00' });
    expect(back.border?.diagonalUp).toBe(true);
    expect(back.border?.diagonalDown).toBe(true);
  });

  it('keeps a diagonal while the user changes something else in the grid', () => {
    // The ordinary edit: somebody makes the cell bold. The diagonal was not what
    // they touched, so it has to come back — which it only can if the grid was
    // handed it in the first place.
    const style: CellStyleModel = {
      border: { diagonal: { style: 'thin', color: 'FF00FF00' }, diagonalUp: true },
    };
    const back = styleAfterTheGrid(style, (cell) => {
      cell.s = { ...(cell.s as Record<string, unknown>), bl: 1 } as ICellData['s'];
    });

    expect(back.font?.bold).toBe(true);
    expect(back.border?.diagonal?.style).toBe('thin');
    expect(back.border?.diagonalUp).toBe(true);
  });

  it('carries shrink to fit, a rotation, and stacked text', () => {
    expect(styleAfterTheGrid({ alignment: { shrinkToFit: true } }).alignment?.shrinkToFit).toBe(true);
    expect(styleAfterTheGrid({ alignment: { textRotation: 45 } }).alignment?.textRotation).toBe(45);
    expect(styleAfterTheGrid({ alignment: { textRotation: 255 } }).alignment?.textRotation).toBe(255);
  });
});

describe('what the grid cannot show is kept from the model', () => {
  it('keeps a pattern fill and its background colour when a value is typed', () => {
    // Univer states one background colour and no pattern: adopting the style it
    // hands back would flatten the fill of every cell anyone edits.
    const style: CellStyleModel = { fill: { pattern: 'darkGray', fgColor: 'FFAAAAAA', bgColor: 'FFBBBBBB' } };
    const back = styleAfterTheGrid(style, (cell) => {
      cell.v = 'modifié';
    });

    expect(back.fill).toEqual({ pattern: 'darkGray', fgColor: 'FFAAAAAA', bgColor: 'FFBBBBBB' });
  });

  it('keeps an indent and a reading order it has no control for', () => {
    const style: CellStyleModel = { alignment: { horizontal: 'left', indent: 2, readingOrder: 2 } };
    const back = styleAfterTheGrid(style, (cell) => {
      cell.v = 'modifié';
    });

    expect(back.alignment?.indent).toBe(2);
    expect(back.alignment?.readingOrder).toBe(2);
  });

  it('keeps a rotation the two sides do not encode the same way', () => {
    // Excel writes the counter-clockwise quarter turn as 0–90 and the other way as
    // 91–180; this conversion carries the first and refuses to guess the second,
    // so the model keeps it instead of the grid flattening it.
    const back = styleAfterTheGrid({ alignment: { textRotation: 135 } }, (cell) => {
      cell.v = 'modifié';
    });

    expect(back.alignment?.textRotation).toBe(135);
  });
});

describe('a style the user changed wins', () => {
  it('adopts the background the grid reports', () => {
    const style: CellStyleModel = { fill: { pattern: 'darkGray', fgColor: 'FFAAAAAA', bgColor: 'FFBBBBBB' } };
    const back = styleAfterTheGrid(style, (cell) => {
      cell.s = { bg: { rgb: '#FF0000' } };
    });

    expect(back.fill).toEqual({ pattern: 'solid', fgColor: 'FFFF0000' });
  });

  it('adopts a bold the grid reports', () => {
    const back = styleAfterTheGrid({}, (cell) => {
      cell.s = { bl: 1 };
    });

    expect(back.font?.bold).toBe(true);
  });
});

describe('superscript, subscript and the double underline', () => {
  it('states them to the grid in its own terms', () => {
    expect(toUniverStyle({ font: { vertAlign: 'superscript' } })?.va).toBe(3);
    expect(toUniverStyle({ font: { vertAlign: 'subscript' } })?.va).toBe(2);
    expect(toUniverStyle({ font: { underline: true } })?.ul).toEqual({ s: 1 });
    expect(toUniverStyle({ font: { underline: true, underlineStyle: 'double' } })?.ul).toEqual({ s: 1, t: 10 });
    expect(toUniverStyle({ font: { underline: true, underlineStyle: 'doubleAccounting' } })?.ul).toEqual({ s: 1, t: 10 });
  });

  it('carries them both ways', () => {
    expect(styleAfterTheGrid({ font: { vertAlign: 'superscript' } }).font?.vertAlign).toBe('superscript');
    expect(styleAfterTheGrid({ font: { vertAlign: 'subscript' } }).font?.vertAlign).toBe('subscript');
    expect(styleAfterTheGrid({ font: { underline: true, underlineStyle: 'double' } }).font).toMatchObject({
      underline: true,
      underlineStyle: 'double',
    });
  });

  it('adopts a superscript the user applied in the grid', () => {
    const back = styleAfterTheGrid({}, (cell) => {
      cell.s = { va: 3 };
    });

    expect(back.font?.vertAlign).toBe('superscript');
  });
});

describe('what the grid cannot show is restored while its stand-in is unchanged', () => {
  const palette = [
    'FFFFFFFF', 'FF000000', 'FFE7E6E6', 'FF44546A', 'FF4472C4', 'FFED7D31',
    'FFA5A5A5', 'FFFFC000', 'FF5B9BD5', 'FF70AD47', 'FF0563C1', 'FF954F72',
  ];

  it('keeps a theme colour when the user makes the cell bold', () => {
    const style: CellStyleModel = {
      font: { color: 'FF4472C4', colorTheme: { theme: 4 } },
      fill: { pattern: 'solid', fgColor: 'FF8FAADC', fgTheme: { theme: 4, tint: 0.4 } },
      border: { top: { style: 'thin', color: 'FF4472C4', colorTheme: { theme: 4 } } },
    };
    const back = styleAfterTheGrid(style, (cell) => {
      cell.s = { ...(cell.s as Record<string, unknown>), bl: 1 } as ICellData['s'];
    });

    expect(back.font?.bold).toBe(true);
    expect(back.font?.colorTheme).toEqual({ theme: 4 });
    expect(back.fill?.fgTheme).toEqual({ theme: 4, tint: 0.4 });
    expect(back.border?.top?.colorTheme).toEqual({ theme: 4 });
  });

  it('drops the theme reference when the user picks another colour', () => {
    const back = styleAfterTheGrid({ font: { color: 'FF4472C4', colorTheme: { theme: 4 } } }, (cell) => {
      cell.s = { ...(cell.s as Record<string, unknown>), cl: { rgb: '#FF0000' } } as ICellData['s'];
    });

    expect(back.font?.color).toBe('FFFF0000');
    expect(back.font?.colorTheme).toBeUndefined();
  });

  it('keeps a gradient and a pattern fill when the user makes the cell italic', () => {
    const gradient: CellStyleModel = {
      fill: {
        pattern: 'solid',
        fgColor: 'FF0000FF',
        gradient: {
          degree: 90,
          stops: [
            { position: 0, color: 'FF0000FF' },
            { position: 1, color: 'FFFFFFFF' },
          ],
        },
      },
    };
    const italic = (cell: ICellData): void => {
      cell.s = { ...(cell.s as Record<string, unknown>), it: 1 } as ICellData['s'];
    };
    expect(toUniverStyle(gradient)?.bg?.rgb).toBe('#0000FF');
    expect(styleAfterTheGrid(gradient, italic).fill?.gradient?.stops).toHaveLength(2);

    const pattern: CellStyleModel = { fill: { pattern: 'darkGray', fgColor: 'FFAAAAAA', bgColor: 'FFBBBBBB' } };
    expect(styleAfterTheGrid(pattern, italic).fill).toEqual(pattern.fill);
  });

  it('drops the gradient when the user paints the cell', () => {
    const back = styleAfterTheGrid(
      { fill: { fgColor: 'FF0000FF', gradient: { stops: [{ position: 0, color: 'FF0000FF' }] } } },
      (cell) => {
        cell.s = { bg: { rgb: '#00FF00' } };
      },
    );

    expect(back.fill).toEqual({ pattern: 'solid', fgColor: 'FF00FF00' });
  });

  it('keeps an accounting underline while the line stays on', () => {
    const style: CellStyleModel = { font: { underline: true, underlineStyle: 'doubleAccounting' } };
    const back = styleAfterTheGrid(style, (cell) => {
      cell.s = { ...(cell.s as Record<string, unknown>), bl: 1 } as ICellData['s'];
    });

    expect(back.font?.underlineStyle).toBe('doubleAccounting');
  });

  it('carries the theme palette through', () => {
    const workbook = createEmptyWorkbook();
    workbook.themePalette = palette;
    const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;

    expect(fromUniverWorkbook(snapshot, { previous: workbook }).themePalette).toEqual(palette);
  });
});
