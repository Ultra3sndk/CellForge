/**
 * Sheet view settings, and whether they survive a save.
 *
 * A workbook carries more than what it contains: whether the grid is drawn,
 * which zoom it was last looked at through, and which way the sheet reads. None
 * of that changes a value, and all of it is noticed by whoever set it — a save
 * that quietly put the gridlines back has undone their work just as surely as a
 * lost formula would, which is why these settings live in the model instead of
 * being regenerated from nothing.
 *
 * The fixtures are built by putting the settings into a written file, because the
 * writer is exactly what used to drop them: the point is to hand the reader
 * something this project did not produce.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue, type SheetModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/**
 * Writes a one-cell workbook whose sheet view carries the given attributes.
 *
 * @param attributes Attributes to put on `<sheetView>`, without the ones the
 *   writer states itself.
 * @returns The archive content.
 */
async function workbookWithView(attributes: string): Promise<Uint8Array> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'titre');
  const bytes = await writeWorkbook(workbook);
  return withPart(bytes, 'xl/worksheets/sheet1.xml', (part) =>
    part.replace(/<sheetView\b[^>]*/, (opening) => `<sheetView${attributes}${opening.slice('<sheetView'.length)}`),
  );
}

/**
 * Reads the `<sheetView>` opening tag out of a written archive.
 *
 * @param bytes Archive content.
 * @returns The tag as written.
 */
function viewTagOf(bytes: Uint8Array): string {
  return /<sheetView\b[^>]*>/.exec(partOf(bytes, 'xl/worksheets/sheet1.xml'))?.[0] ?? '';
}

describe('reading sheet view settings', () => {
  it('reads the gridline setting, the zoom, and the direction', async () => {
    const { model } = await readWorkbook(await workbookWithView(' showGridLines="0" zoomScale="150" rightToLeft="1"'));
    const sheet = model.sheets[0]!;
    expect(sheet.showGridLines).toBe(false);
    expect(sheet.zoomScale).toBe(150);
    expect(sheet.rightToLeft).toBe(true);
  });

  it('says nothing when the view states nothing, rather than stating a default', async () => {
    // A model that claimed "gridlines on" for a file that never mentioned them
    // would turn every save into an edit of the file's views.
    const { model } = await readWorkbook(await writeWorkbook(plainWorkbook()));
    const sheet = model.sheets[0]!;
    expect(sheet.showGridLines).toBeUndefined();
    expect(sheet.zoomScale).toBeUndefined();
    expect(sheet.rightToLeft).toBeUndefined();
  });

  it('reads a false as false, and not as an absent attribute', async () => {
    const { model } = await readWorkbook(await workbookWithView(' rightToLeft="0" showGridLines="1"'));
    const sheet = model.sheets[0]!;
    expect(sheet.rightToLeft).toBe(false);
    expect(sheet.showGridLines).toBe(true);
  });
});

describe('writing sheet view settings', () => {
  it('puts back what the file held', async () => {
    const { model } = await readWorkbook(await workbookWithView(' showGridLines="0" zoomScale="150" rightToLeft="1"'));
    const tag = viewTagOf(await writeWorkbook(model));
    expect(tag).toContain('showGridLines="0"');
    expect(tag).toContain('zoomScale="150"');
    expect(tag).toContain('rightToLeft="1"');
  });

  it('keeps what the library states on that element', async () => {
    // The element is patched, not replaced: `workbookViewId` is required by the
    // schema and `tabSelected` marks the sheet the workbook opens on.
    const { model } = await readWorkbook(await workbookWithView(' showGridLines="0"'));
    const tag = viewTagOf(await writeWorkbook(model));
    expect(tag).toContain('workbookViewId="0"');
    expect(tag).toContain('tabSelected="1"');
  });

  it('states nothing when the model says nothing', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'titre');
    const tag = viewTagOf(await writeWorkbook(workbook));
    expect(tag).not.toContain('showGridLines');
    expect(tag).not.toContain('zoomScale');
    expect(tag).not.toContain('rightToLeft');
  });

  it('writes a setting the model states but the file never had', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'titre');
    sheet.showGridLines = false;
    sheet.zoomScale = 75;
    const tag = viewTagOf(await writeWorkbook(workbook));
    expect(tag).toContain('showGridLines="0"');
    expect(tag).toContain('zoomScale="75"');
  });

  it('reads and writes the rest of what the two elements say', async () => {
    // Attributes nobody in this application can set: a file that states them is
    // the only place they come from, and a save is the only place they can be
    // lost. They are checked together because they travel together.
    const { model } = await readWorkbook(
      await workbookWithView(' showZeros="0" showFormulas="1" showRowColHeaders="0" view="pageLayout" zoomScaleNormal="120"'),
    );
    const sheet = model.sheets[0]!;
    expect(sheet.showZeros).toBe(false);
    expect(sheet.showFormulas).toBe(true);
    expect(sheet.showRowColHeaders).toBe(false);
    expect(sheet.viewMode).toBe('pageLayout');
    expect(sheet.zoomScaleNormal).toBe(120);

    const tag = viewTagOf(await writeWorkbook(model));
    expect(tag).toContain('showZeros="0"');
    expect(tag).toContain('showFormulas="1"');
    expect(tag).toContain('showRowColHeaders="0"');
    expect(tag).toContain('view="pageLayout"');
    expect(tag).toContain('zoomScaleNormal="120"');
  });

  it('reads and writes what the default layout says', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'titre');
    const bytes = await writeWorkbook(workbook);
    // The attributes are added to the opening tag rather than replacing it: a
    // regex that swallows everything up to `>` eats the `/` of a self-closing
    // element and leaves a part no reader can make sense of, which is a mistake
    // this fixture made once.
    const foreign = withPart(bytes, 'xl/worksheets/sheet1.xml', (part) =>
      part.replace(/<sheetFormatPr\b[^>]*/, (opening) =>
        `<sheetFormatPr baseColWidth="10" zeroHeight="1" customHeight="1" thickTop="1" thickBottom="1"${opening.slice('<sheetFormatPr'.length)}`,
      ),
    );
    const { model } = await readWorkbook(foreign);
    const sheet = model.sheets[0]!;
    expect(sheet.baseColWidth).toBe(10);
    expect(sheet.zeroHeight).toBe(true);
    expect(sheet.customHeight).toBe(true);
    expect(sheet.thickTop).toBe(true);
    expect(sheet.thickBottom).toBe(true);

    const format = /<sheetFormatPr\b[^>]*>/.exec(partOf(await writeWorkbook(model), 'xl/worksheets/sheet1.xml'))?.[0] ?? '';
    expect(format).toContain('baseColWidth="10"');
    expect(format).toContain('zeroHeight="1"');
    expect(format).toContain('customHeight="1"');
    expect(format).toContain('thickTop="1"');
    expect(format).toContain('thickBottom="1"');
  });

  it('leaves a view mode it does not know alone', async () => {
    // A view this application has no name for is not written back as a guess.
    const { model } = await readWorkbook(await workbookWithView(' view="pageBreakPreview"'));
    expect(model.sheets[0]!.viewMode).toBe('pageBreakPreview');
    const { model: unknown } = await readWorkbook(await workbookWithView(' view="somethingElse"'));
    expect(unknown.sheets[0]!.viewMode).toBeUndefined();
  });

  it('carries the view attributes it has no name for', async () => {
    // Excel writes more of them than this application models, and adds more over
    // time. A field per attribute is a race nobody wins; keeping the rest by name
    // and value is what closes the family.
    const { model } = await readWorkbook(
      await workbookWithView(' showRuler="0" showOutlineSymbols="0" defaultGridColor="0" topLeftCell="D9"'),
    );
    const sheet = model.sheets[0]!;
    expect([...(sheet.preservedViewAttributes ?? [])].sort()).toEqual([
      ['defaultGridColor', '0'],
      ['showOutlineSymbols', '0'],
      ['showRuler', '0'],
      ['topLeftCell', 'D9'],
    ]);

    const tag = viewTagOf(await writeWorkbook(model));
    expect(tag).toContain('showRuler="0"');
    expect(tag).toContain('showOutlineSymbols="0"');
    expect(tag).toContain('defaultGridColor="0"');
    expect(tag).toContain('topLeftCell="D9"');
  });

  it('does not keep a copy of an attribute the model names', async () => {
    // Two statements of the same name in one element is a part no reader can
    // trust, and a preserved copy would contradict a field the user changed.
    const { model } = await readWorkbook(await workbookWithView(' showZeros="0" zoomScale="150" tabSelected="1"'));
    const sheet = model.sheets[0]!;
    expect(sheet.preservedViewAttributes).toBeUndefined();
    expect(sheet.showZeros).toBe(false);

    const tag = viewTagOf(await writeWorkbook(model));
    expect(tag.match(/showZeros=/g)).toHaveLength(1);
  });

  it('lets a named field win over a remembered one', () => {
    // A model built by hand could hold both; the field is what the application
    // understands, and it is what the user changed.
    const sheet = createEmptyWorkbook({ firstSheetName: 'Feuille' }).sheets[0]!;
    sheet.zoomScale = 150;
    sheet.preservedViewAttributes = new Map([
      ['zoomScale', '999'],
      ['showRuler', '0'],
    ]);
    return writeWorkbook(sheetWorkbook(sheet)).then((bytes) => {
      const tag = viewTagOf(bytes);
      expect(tag).toContain('zoomScale="150"');
      expect(tag).not.toContain('999');
      expect(tag).toContain('showRuler="0"');
    });
  });

  it('survives three round trips unchanged', async () => {
    // The non-regression guard: a setting that came back once but drifted on the
    // second save would still be a loss, just a slower one.
    let bytes = await writeWorkbook(plainWorkbook());
    bytes = await withPartAndRead(
      bytes,
      ' showGridLines="0" zoomScale="150" rightToLeft="1" showZeros="0" view="pageLayout" zoomScaleNormal="120"',
    );
    for (let turn = 0; turn < 3; turn += 1) {
      const { model } = await readWorkbook(bytes);
      bytes = await writeWorkbook(model);
    }
    const tag = viewTagOf(bytes);
    expect(tag).toContain('showGridLines="0"');
    expect(tag).toContain('zoomScale="150"');
    expect(tag).toContain('rightToLeft="1"');
    expect(tag).toContain('showZeros="0"');
    expect(tag).toContain('view="pageLayout"');
    expect(tag).toContain('zoomScaleNormal="120"');
  });
});

/**
 * Wraps one sheet in a workbook.
 *
 * @param sheet Sheet to wrap.
 * @returns A workbook holding just it.
 */
function sheetWorkbook(sheet: SheetModel) {
  return { ...createEmptyWorkbook({ firstSheetName: 'Feuille' }), sheets: [sheet] };
}

/**
 * Builds a workbook with a value.
 *
 * @returns A populated workbook.
 */
function plainWorkbook() {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'titre');
  return workbook;
}

/**
 * Puts view attributes into a written archive and reads it back.
 *
 * @param bytes Archive to edit.
 * @param attributes Attributes to set on the sheet view.
 * @returns The content of the archive, ready to be written again.
 */
async function withPartAndRead(bytes: Uint8Array, attributes: string): Promise<Uint8Array> {
  const foreign = await withPart(bytes, 'xl/worksheets/sheet1.xml', (part) =>
    part.replace(/<sheetView\b[^>]*/, (opening) => `<sheetView${attributes}${opening.slice('<sheetView'.length)}`),
  );
  const { model } = await readWorkbook(foreign);
  return writeWorkbook(model);
}
