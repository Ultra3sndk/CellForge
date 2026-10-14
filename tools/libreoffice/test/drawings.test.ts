/**
 * LibreOffice headless re-save of a workbook that holds a picture and a shape.
 *
 * Skips when soffice is absent. When present, asks LibreOffice to convert the
 * file and checks that a picture survives — LibreOffice rewrites the drawing and
 * its media, so what comes back is carried or lifted, never byte-identical.
 */

import { describe, expect, it } from 'vitest';

import { addDrawing, createEmptyWorkbook, createImage, createShape, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { findSoffice } from '../find-soffice.js';
import { recalcWithLibreOffice } from '../recalc.js';

const soffice = findSoffice();

/** A valid 1 × 1 PNG. */
const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (character) => character.charCodeAt(0),
);

describe.runIf(soffice !== undefined)('LibreOffice drawing round-trip', () => {
  it('keeps a picture and a shape after a headless re-save', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    addDrawing(sheet, createImage(sheet, { data: PNG_1X1, at: 'C3' }));
    addDrawing(sheet, createShape(sheet, { preset: 'rect', at: 'F3', text: 'Forme LibreOffice' }));

    const { bytes } = recalcWithLibreOffice(await writeWorkbook(workbook));
    const { model } = await readWorkbook(bytes);
    const media = [...model.preservedParts.keys()].some((name) => name.startsWith('xl/media/'));
    const pictures = model.sheets[0]?.drawings?.some((drawing) => drawing.kind === 'image') === true;
    expect(pictures || media).toBe(true);
    const drawings = [...model.preservedParts.entries()].some(
      ([name, content]) => /^xl\/drawings\/drawing\d+\.xml$/.test(name) && new TextDecoder().decode(content).includes('Forme LibreOffice'),
    );
    const lifted = model.sheets[0]?.drawings?.some((drawing) => drawing.shape?.text === 'Forme LibreOffice') === true;
    expect(drawings || lifted).toBe(true);
  });
});

describe.runIf(soffice === undefined)('LibreOffice absent', () => {
  it('skips the drawing harness', () => {
    expect(soffice).toBeUndefined();
  });
});
