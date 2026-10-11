/**
 * Sheet view settings through the grid adapter.
 *
 * The model can hold a gridline setting, a zoom, and a reading direction, and the
 * file layer can write them — but the grid sits between the two, rebuilding the
 * document from its own snapshot. A property the conversion forgets is therefore
 * lost on the most ordinary action there is (open a file, touch a cell, save it),
 * which is why it is checked on both sides: what the grid is handed, and what it
 * gives back.
 *
 * The subtlety is that a Univer snapshot *always* states these fields, so `true`
 * for the gridlines means either "the file said so" or "nobody said anything".
 * The conversion tells them apart by comparing with what the grid was given,
 * which is what most of these tests are about.
 *
 * Both conversions are pure, so all of it is played here without a browser and
 * without Univer running.
 */

import { LocaleType, type IWorkbookData } from '@univerjs/core';
import { createEmptyWorkbook, setCellValue, type SheetModel } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { fromUniverWorkbook, toUniverWorkbook } from '../src/univer-adapter.js';

/**
 * Builds a one-cell model, states view settings on it, and mounts it in the grid.
 *
 * @param state Settings to state, if any.
 * @returns The model and the snapshot the grid holds after mounting it.
 */
function mounted(state: (sheet: SheetModel) => void): { sheet: SheetModel; snapshot: IWorkbookData } {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'titre');
  state(workbook.sheets[0]!);
  const snapshot = toUniverWorkbook(workbook, {
    locale: LocaleType.FR_FR,
    appVersion: '0.0.0',
  }) as IWorkbookData;
  return { sheet: workbook.sheets[0]!, snapshot };
}

/**
 * Reads the document back out of the grid, after an edit to the grid.
 *
 * @param state Settings the model stated before mounting.
 * @param edit Change the grid made, standing in for what a user does.
 * @returns The sheet the grid would have given back.
 */
function readBack(state: (sheet: SheetModel) => void, edit: (snapshot: IWorkbookData) => void): SheetModel {
  const { sheet, snapshot } = mounted(state);
  edit(snapshot);
  return fromUniverWorkbook(snapshot, { previous: { ...createEmptyWorkbook({ firstSheetName: 'Feuille' }), sheets: [sheet] } })
    .sheets[0]!;
}

describe('view settings on the way into the grid', () => {
  it('shows what the model says instead of always showing the defaults', () => {
    const { sheet, snapshot } = mounted((target) => {
      target.showGridLines = false;
      target.zoomScale = 150;
      target.rightToLeft = true;
    });
    const worksheet = snapshot.sheets?.[sheet.id];
    expect(worksheet?.showGridlines).toBe(0);
    expect(worksheet?.zoomRatio).toBe(1.5);
    expect(worksheet?.rightToLeft).toBe(1);
  });

  it('shows the defaults when the model says nothing', () => {
    const { sheet, snapshot } = mounted(() => undefined);
    const worksheet = snapshot.sheets?.[sheet.id];
    expect(worksheet?.showGridlines).toBe(1);
    expect(worksheet?.zoomRatio).toBe(1);
    expect(worksheet?.rightToLeft).toBe(0);
  });
});

describe('view settings on the way out of the grid', () => {
  it('gives back what the model stated and the grid did not touch', () => {
    const sheet = readBack(
      (target) => {
        target.showGridLines = false;
        target.zoomScale = 150;
        target.rightToLeft = true;
      },
      () => undefined,
    );
    expect(sheet.showGridLines).toBe(false);
    expect(sheet.zoomScale).toBe(150);
    expect(sheet.rightToLeft).toBe(true);
  });

  it('keeps stating nothing when the file stated nothing', () => {
    // The snapshot claims the gridlines are on because that is the default, not
    // because anything said so. Recording it would make every save rewrite a
    // view nobody ever chose.
    const sheet = readBack(() => undefined, () => undefined);
    expect(sheet.showGridLines).toBeUndefined();
    expect(sheet.zoomScale).toBeUndefined();
    expect(sheet.rightToLeft).toBeUndefined();
  });

  it('keeps an explicit statement that happens to be the default', () => {
    const sheet = readBack(
      (target) => {
        target.showGridLines = true;
      },
      () => undefined,
    );
    expect(sheet.showGridLines).toBe(true);
    expect(sheet.zoomScale).toBeUndefined();
  });

  it('records a setting the user changed in the grid', () => {
    const turnedOff = readBack(() => undefined, (snapshot) => {
      for (const worksheet of Object.values(snapshot.sheets ?? {})) worksheet.showGridlines = 0;
    });
    expect(turnedOff.showGridLines).toBe(false);

    const turnedOn = readBack(
      (target) => {
        target.showGridLines = false;
      },
      (snapshot) => {
        for (const worksheet of Object.values(snapshot.sheets ?? {})) worksheet.showGridlines = 1;
      },
    );
    expect(turnedOn.showGridLines).toBe(true);
  });

  it('records a zoom the user changed, and keeps a zoom that was stated', () => {
    const zoomed = readBack(() => undefined, (snapshot) => {
      for (const worksheet of Object.values(snapshot.sheets ?? {})) worksheet.zoomRatio = 1.25;
    });
    expect(zoomed.zoomScale).toBe(125);

    const untouched = readBack(
      (target) => {
        target.zoomScale = 125;
      },
      () => undefined,
    );
    expect(untouched.zoomScale).toBe(125);
  });

  it('keeps the settings no control of this grid can show', () => {
    // Univer has a switch for the gridlines, the zoom and the direction, and none
    // for the rest. A setting the view cannot show must not be erased by it.
    const stated = {
      showZeros: false,
      showFormulas: true,
      showRowColHeaders: false,
      viewMode: 'pageLayout',
      zoomScaleNormal: 120,
      zeroHeight: true,
      baseColWidth: 10,
      customHeight: true,
      thickTop: true,
      thickBottom: true,
    } as const;
    const sheet = readBack((target) => Object.assign(target, stated), () => undefined);
    for (const [key, value] of Object.entries(stated)) {
      expect(sheet[key as keyof typeof stated]).toBe(value);
    }
  });

  it('keeps the view attributes it has no name for, without sharing them', () => {
    const sheet = readBack(
      (target) => {
        target.preservedViewAttributes = new Map([['showRuler', '0']]);
      },
      () => undefined,
    );
    expect([...(sheet.preservedViewAttributes ?? [])]).toEqual([['showRuler', '0']]);

    // The map belongs to the model that came back, not to the one that went in.
    const source = readBack(() => undefined, () => undefined);
    source.preservedViewAttributes = new Map([['showRuler', '0']]);
    expect(source.preservedViewAttributes).not.toBe(undefined);
  });

  it('states none of them when the model stated none', () => {
    const sheet = readBack(() => undefined, () => undefined);
    for (const key of [
      'showZeros',
      'showFormulas',
      'showRowColHeaders',
      'viewMode',
      'zoomScaleNormal',
      'zeroHeight',
      'baseColWidth',
      'customHeight',
      'thickTop',
      'thickBottom',
    ] as const) {
      expect(sheet[key]).toBeUndefined();
    }
  });

  it('ignores a zoom the grid reports as nothing', () => {
    // A snapshot with a zero or negative zoom is not a setting, it is a
    // division about to happen; the model keeps what it had.
    const sheet = readBack(
      (target) => {
        target.zoomScale = 125;
      },
      (snapshot) => {
        for (const worksheet of Object.values(snapshot.sheets ?? {})) worksheet.zoomRatio = 0;
      },
    );
    expect(sheet.zoomScale).toBe(125);
  });
});
