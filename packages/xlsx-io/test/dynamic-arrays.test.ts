/**
 * The spill flag, through a file.
 *
 * A dynamic array formula is written as an array formula over its spill range with
 * the cell marked `cm="1"` (the `XLDAPR` record of `xl/metadata.xml`); the cells it
 * filled hold their values. The model says the same with `D` and the range in `F`.
 * A legacy array formula has the range but not the mark, and the two must not be
 * taken for each other.
 */

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCell, setCellValue, type CellModel, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';

function parts(bytes: Uint8Array): Record<string, string> {
  const files = unzipSync(bytes);
  return Object.fromEntries(Object.entries(files).map(([name, data]) => [name, strFromU8(data)]));
}

function spillWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Spill' });
  const sheet = workbook.sheets[0]!;
  [3, 1, 2].forEach((value, index) => setCellValue(sheet, `A${index + 1}`, value));
  setCell(sheet, 'C1', { t: 'n', v: 1, f: 'SORT(A1:A3)', F: 'C1:C3', D: true });
  setCell(sheet, 'C2', { t: 'n', v: 2 });
  setCell(sheet, 'C3', { t: 'n', v: 3 });
  return workbook;
}

async function roundTrip(workbook: WorkbookModel): Promise<{ model: WorkbookModel; bytes: Uint8Array }> {
  const bytes = await writeWorkbook(workbook);
  return { model: (await readWorkbook(bytes)).model, bytes };
}

function cellsOf(model: WorkbookModel): Map<string, CellModel> {
  return model.sheets[0]!.cells;
}

describe('a dynamic array formula in a file', () => {
  it('is written as an array formula over its range, marked dynamic', async () => {
    const files = parts(await writeWorkbook(spillWorkbook()));
    const sheet = files['xl/worksheets/sheet1.xml']!;

    expect(sheet).toMatch(/<c r="C1"[^>]* cm="1"[^>]*><f [^>]*\bref="C1:C3"[^>]*\bt="array"[^>]*>_xlfn\._xlws\.SORT\(A1:A3\)<\/f><v>1<\/v><\/c>/);
    // The cells it filled are plain values, as Excel stores them.
    expect(sheet).toMatch(/<c r="C2"[^>]*><v>2<\/v><\/c>/);
    expect(sheet).not.toMatch(/<c r="C2"[^>]*cm=/);
    expect(files['xl/metadata.xml']).toContain('XLDAPR');
    expect(files['xl/metadata.xml']).toContain('fDynamic="1"');
    expect(files['[Content_Types].xml']).toContain('/xl/metadata.xml');
  });

  it('comes back with the flag, the range and the filled cells', async () => {
    const { model } = await roundTrip(spillWorkbook());
    const cells = cellsOf(model);

    expect(cells.get('C1')).toMatchObject({ t: 'n', v: 1, f: 'SORT(A1:A3)', F: 'C1:C3', D: true });
    expect(cells.get('C2')).toMatchObject({ t: 'n', v: 2 });
    expect(cells.get('C3')).toMatchObject({ t: 'n', v: 3 });
    expect(cells.get('C2')?.f).toBeUndefined();
    expect(cells.get('C2')?.D).toBeUndefined();
  });

  it('survives three round trips unchanged', async () => {
    const first = await roundTrip(spillWorkbook());
    const second = await roundTrip(first.model);
    const third = await roundTrip(second.model);
    const summary = (model: WorkbookModel): string =>
      JSON.stringify([...cellsOf(model)].map(([key, cell]) => [key, cell.t, cell.v, cell.f, cell.F, cell.D]));

    expect(summary(second.model)).toBe(summary(first.model));
    expect(summary(third.model)).toBe(summary(first.model));
  });

  it('keeps spilled text, logicals and errors with their types', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Types' });
    const sheet = workbook.sheets[0]!;
    setCell(sheet, 'A1', { t: 's', v: 'one', f: 'HSTACK("one",TRUE,#N/A)', F: 'A1:C1', D: true });
    setCell(sheet, 'B1', { t: 'b', v: true });
    setCell(sheet, 'C1', { t: 'e', v: '#N/A' });
    const cells = cellsOf((await roundTrip(workbook)).model);

    expect(cells.get('A1')).toMatchObject({ t: 's', v: 'one', D: true, F: 'A1:C1' });
    expect(cells.get('B1')).toMatchObject({ t: 'b', v: true });
    expect(cells.get('C1')).toMatchObject({ t: 'e', v: '#N/A' });
  });

  it('keeps a two-dimensional spill and a spill of one cell', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Shapes' });
    const sheet = workbook.sheets[0]!;
    setCell(sheet, 'A1', { t: 'n', v: 1, f: 'SEQUENCE(2,2)', F: 'A1:B2', D: true });
    setCell(sheet, 'B1', { t: 'n', v: 2 });
    setCell(sheet, 'A2', { t: 'n', v: 3 });
    setCell(sheet, 'B2', { t: 'n', v: 4 });
    setCell(sheet, 'D1', { t: 'n', v: 8, f: 'XLOOKUP(1,A1:A2,A1:A2)', F: 'D1', D: true });
    const cells = cellsOf((await roundTrip(workbook)).model);

    expect(cells.get('A1')).toMatchObject({ F: 'A1:B2', D: true });
    expect(cells.get('B2')).toMatchObject({ v: 4 });
    expect(cells.get('D1')).toMatchObject({ F: 'D1', D: true, f: 'XLOOKUP(1,A1:A2,A1:A2)' });
  });

  it('does not take a legacy array formula for a dynamic one', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Legacy' });
    const sheet = workbook.sheets[0]!;
    setCell(sheet, 'A1', { t: 'n', v: 1, f: 'ROW(1:2)', F: 'A1:A2' });
    setCell(sheet, 'A2', { t: 'n', v: 2 });
    setCell(sheet, 'C1', { t: 'n', v: 1, f: 'SEQUENCE(2)', F: 'C1:C2', D: true });
    setCell(sheet, 'C2', { t: 'n', v: 2 });
    const { model, bytes } = await roundTrip(workbook);
    const cells = cellsOf(model);

    expect(cells.get('A1')).toMatchObject({ F: 'A1:A2' });
    expect(cells.get('A1')?.D).toBeUndefined();
    expect(cells.get('C1')).toMatchObject({ F: 'C1:C2', D: true });
    expect(parts(bytes)['xl/worksheets/sheet1.xml']).not.toMatch(/<c r="A1"[^>]*cm=/);
  });

  it('keeps several spills on several sheets', async () => {
    const workbook = spillWorkbook();
    const other = createEmptyWorkbook({ firstSheetName: 'Other' }).sheets[0]!;
    other.id = 'second';
    other.name = 'Other';
    workbook.sheets.push(other);
    setCell(other, 'B2', { t: 'n', v: 5, f: 'SEQUENCE(1,2,5)', F: 'B2:C2', D: true });
    setCell(other, 'C2', { t: 'n', v: 6 });
    const { model } = await roundTrip(workbook);

    expect(model.sheets[1]!.cells.get('B2')).toMatchObject({ F: 'B2:C2', D: true });
    expect(model.sheets[1]!.cells.get('C2')).toMatchObject({ v: 6 });
    expect(model.sheets[0]!.cells.get('C1')).toMatchObject({ F: 'C1:C3', D: true });
  });

  it('is not reported as degraded', async () => {
    const report = (await readWorkbook(await writeWorkbook(spillWorkbook()))).report;
    const features = [...report.degraded, ...report.dropped].map((finding) => finding.feature);

    expect(features.join(' ')).not.toMatch(/array|dynamic|spill/i);
  });

  it('keeps the flag of a formula that has no range of its own, as a hand-built model may', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Bare' });
    setCell(workbook.sheets[0]!, 'A1', { t: 'n', v: 1, f: 'SEQUENCE(1)', D: true });
    const cell = cellsOf((await roundTrip(workbook)).model).get('A1');

    expect(cell).toMatchObject({ f: 'SEQUENCE(1)', D: true });
  });
});
