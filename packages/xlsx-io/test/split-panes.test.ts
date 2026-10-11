/**
 * Split views.
 *
 * A sheet can be divided two ways: a *frozen* pane keeps rows or columns on
 * screen, and a *split* puts a divider where the user dragged it. The format
 * tells them apart with one attribute, and the library this project writes
 * through knows only the first — a split was dropped without a word, and, more
 * subtly, nothing in the model said the file had ever had one.
 *
 * Nothing here is drawn by the grid either: the split is carried as the file
 * wrote it, which is the rule for everything the interface cannot show.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/** A split view, as Excel writes one. */
const SPLIT = '<pane xSplit="2000" ySplit="1200" topLeftCell="C4" activePane="bottomRight" state="split"/>';

/**
 * Builds a workbook whose sheet view holds the given children.
 *
 * @param children Children to put inside `<sheetView>`.
 * @returns The archive content.
 */
async function workbookWithView(children: string): Promise<Uint8Array> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'titre');
  const bytes = await writeWorkbook(workbook);
  return withPart(bytes, 'xl/worksheets/sheet1.xml', (part) =>
    part.replace(/<sheetView\b[^>]*(\/>|>)/, (opening) =>
      opening.endsWith('/>') ? `${opening.slice(0, -2)}>${children}</sheetView>` : `${opening}${children}</sheetView>`,
    ),
  );
}

/**
 * Reads the `<sheetView>` element out of a written archive.
 *
 * @param bytes Archive content.
 * @returns The element as written.
 */
function viewElementOf(bytes: Uint8Array): string {
  return /<sheetView\b[\s\S]*?<\/sheetView>/.exec(partOf(bytes, 'xl/worksheets/sheet1.xml'))?.[0] ?? '';
}

describe('reading a split view', () => {
  it('reads where the divider was dragged, and where the view starts', async () => {
    const { model } = await readWorkbook(await workbookWithView(SPLIT));

    expect(model.sheets[0]!.splitPanes).toEqual({
      x: 2000,
      y: 1200,
      topLeftCell: 'C4',
      activePane: 'bottomRight',
    });
  });

  it('does not mistake a frozen pane for a split', async () => {
    // The one attribute the two differ by. Read as frozen, a split would move the
    // sheet's rows instead of dividing it, which is a different document.
    const frozen = '<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/>';
    const { model } = await readWorkbook(await workbookWithView(frozen));

    expect(model.sheets[0]!.splitPanes).toBeUndefined();
    expect(model.sheets[0]!.panes).toEqual({ frozenRows: 1, frozenCols: 2 });
  });

  it('says nothing when the view is not split', async () => {
    const { model } = await readWorkbook(await workbookWithView('<selection activeCell="A1" sqref="A1"/>'));

    expect(model.sheets[0]!.splitPanes).toBeUndefined();
  });
});

describe('writing a split view', () => {
  it('puts it back where the library would have lost it', async () => {
    const { model } = await readWorkbook(await workbookWithView(SPLIT));
    const view = viewElementOf(await writeWorkbook(model));

    expect(view).toContain('state="split"');
    expect(view).toContain('xSplit="2000"');
    expect(view).toContain('ySplit="1200"');
    expect(view).toContain('topLeftCell="C4"');
  });

  it('replaces the pane rather than adding one, since a sheet has one', async () => {
    // A model that holds both a frozen pane and a split is stating one too many:
    // the split is what the file said, and the file gets one `<pane>`.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'titre');
    sheet.panes = { frozenRows: 1, frozenCols: 0 };
    sheet.splitPanes = { y: 1200, topLeftCell: 'A2' };

    const view = viewElementOf(await writeWorkbook(workbook));

    expect(view.match(/<pane\b/g)).toHaveLength(1);
    expect(view).toContain('state="split"');
    expect(view).not.toContain('state="frozen"');
  });

  it('states nothing when the model states nothing', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'titre');
    const view = viewElementOf(await writeWorkbook(workbook));

    expect(view).not.toContain('<pane');
  });

  it('survives three round trips unchanged', async () => {
    let bytes = await workbookWithView(SPLIT);
    for (let turn = 0; turn < 3; turn += 1) {
      const { model } = await readWorkbook(bytes);
      bytes = await writeWorkbook(model);
    }
    const { model } = await readWorkbook(bytes);

    expect(model.sheets[0]!.splitPanes).toEqual({
      x: 2000,
      y: 1200,
      topLeftCell: 'C4',
      activePane: 'bottomRight',
    });
  });
});
