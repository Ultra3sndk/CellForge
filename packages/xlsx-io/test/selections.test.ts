/**
 * The cursor position and the selection.
 *
 * Excel states, on every sheet, which cell the cursor sat on and which areas were
 * selected. Nothing about it changes a value, and everything about it is noticed
 * by whoever reopens the file: a workbook that comes back pointing at A1 has lost
 * the place its reader left.
 *
 * It is carried as the file stated it, per pane, rather than rebuilt from the
 * grid: the application does not model a live cursor, and a file that reopens
 * where it said is what every other reader expects. What matters here is that the
 * element goes back exactly as it came, and that the empty selection the library
 * writes on its own is never mistaken for a statement.
 */

import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

import { partOf, withPart } from './support/archive.js';

/**
 * Writes a one-cell workbook whose sheet view holds the given children.
 *
 * @param children Children to put inside `<sheetView>`, after any pane.
 * @returns The archive content.
 */
async function workbookWithSelections(children: string): Promise<Uint8Array> {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  setCellValue(workbook.sheets[0]!, 'A1', 'titre');
  const bytes = await writeWorkbook(workbook);
  return withPart(bytes, 'xl/worksheets/sheet1.xml', (part) =>
    part.replace(/<sheetView\b[^>]*(\/>|>)/, (opening) =>
      opening.endsWith('/>')
        ? `${opening.slice(0, -2)}>${children}</sheetView>`
        : `${opening}${children}</sheetView>`,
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

describe('reading a selection', () => {
  it('reads the cell the cursor sat on and the areas selected', async () => {
    const { model } = await readWorkbook(
      await workbookWithSelections('<selection pane="bottomRight" activeCell="C7" sqref="C7 D9:E11"/>'),
    );
    expect(model.sheets[0]!.selections).toEqual([{ pane: 'bottomRight', activeCell: 'C7', sqref: 'C7 D9:E11' }]);
  });

  it('reads one selection per pane', async () => {
    const { model } = await readWorkbook(
      await workbookWithSelections(
        '<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/>' +
          '<selection pane="topLeft" activeCell="A1" sqref="A1"/>' +
          '<selection pane="bottomRight" activeCell="C2" sqref="C2"/>',
      ),
    );
    expect(model.sheets[0]!.selections).toEqual([
      { pane: 'topLeft', activeCell: 'A1', sqref: 'A1' },
      { pane: 'bottomRight', activeCell: 'C2', sqref: 'C2' },
    ]);
  });

  it('takes an empty selection for nothing at all', async () => {
    // The library writes `<selection pane="bottomLeft"/>` on its own. Calling that
    // a statement would hand every document a selection nobody chose.
    const plain = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(plain.sheets[0]!, 'A1', 'titre');
    const { model } = await readWorkbook(await writeWorkbook(plain));
    expect(model.sheets[0]!.selections).toBeUndefined();

    const { model: empty } = await readWorkbook(await workbookWithSelections('<selection pane="bottomLeft"/>'));
    expect(empty.sheets[0]!.selections).toBeUndefined();
  });
});

describe('writing a selection', () => {
  it('puts back what the file held', async () => {
    const { model } = await readWorkbook(
      await workbookWithSelections('<selection pane="bottomRight" activeCell="C7" sqref="C7 D9:E11"/>'),
    );
    const view = viewElementOf(await writeWorkbook(model));
    expect(view).toContain('<selection pane="bottomRight" activeCell="C7" sqref="C7 D9:E11"/>');
    expect(view.match(/<selection/g)).toHaveLength(1);
  });

  it('replaces the empty selection the library writes rather than adding to it', async () => {
    // A frozen pane is what makes the library write a `<selection>` of its own,
    // naming the pane and nothing else. Two selections for one pane, one of them
    // empty, would leave a reader to guess which cell the file meant.
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'titre');
    sheet.panes = { frozenRows: 1, frozenCols: 0 };
    sheet.selections = [{ pane: 'bottomLeft', activeCell: 'C7', sqref: 'C7' }];

    const view = viewElementOf(await writeWorkbook(workbook));
    expect(view).toContain('<pane');
    expect(view.match(/<selection/g)).toHaveLength(1);
    expect(view).toContain('activeCell="C7"');
  });

  it('keeps the pane a selection belongs to', async () => {
    const { model } = await readWorkbook(
      await workbookWithSelections(
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>' +
          '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>',
      ),
    );
    const view = viewElementOf(await writeWorkbook(model));
    expect(view).toContain('<pane');
    expect(view).toContain('<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>');
    // The schema puts the selection after the pane, and a reader that finds them
    // the other way round is entitled to ignore the selection.
    expect(view.indexOf('<pane')).toBeLessThan(view.indexOf('<selection'));
  });

  it('states nothing when the model states nothing', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
    setCellValue(workbook.sheets[0]!, 'A1', 'titre');
    const view = viewElementOf(await writeWorkbook(workbook));
    expect(view).not.toContain('activeCell');
  });

  it('survives three round trips unchanged', async () => {
    let bytes = await workbookWithSelections('<selection pane="bottomRight" activeCell="C7" sqref="C7 D9:E11"/>');
    for (let turn = 0; turn < 3; turn += 1) {
      const { model } = await readWorkbook(bytes);
      bytes = await writeWorkbook(model);
    }
    const view = viewElementOf(bytes);
    expect(view).toContain('<selection pane="bottomRight" activeCell="C7" sqref="C7 D9:E11"/>');
  });
});
