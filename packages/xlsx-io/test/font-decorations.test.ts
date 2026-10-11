import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  applyStyleToRange,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import {
  decorationPlan,
  patchWorkbookArchive,
  readWorkbook,
  writeWorkbook,
  type CompatibilityReport,
} from '@cellforge/xlsx-io';

/**
 * Builds a workbook whose header row mixes the three decorations the writer has
 * to carry itself.
 *
 * @returns A populated workbook.
 */
function decoratedWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'italique');
  setCellValue(sheet, 'B1', 'souligné');
  setCellValue(sheet, 'C1', 'barré');
  setCellValue(sheet, 'D1', 'gras italique');
  setCellValue(sheet, 'E1', 'texte simple');
  setCellValue(sheet, 'A2', 'italique seul, sans autre attribut');

  applyStyleToRange(workbook, sheet, parseRange('A1')!, { font: { italic: true } });
  applyStyleToRange(workbook, sheet, parseRange('B1')!, { font: { underline: true } });
  applyStyleToRange(workbook, sheet, parseRange('C1')!, { font: { strike: true } });
  applyStyleToRange(workbook, sheet, parseRange('D1')!, { font: { bold: true, italic: true } });
  applyStyleToRange(workbook, sheet, parseRange('A2')!, { font: { italic: true } });
  return workbook;
}

/**
 * Reads one part out of a written archive.
 *
 * @param bytes Archive content.
 * @param name Entry name.
 * @returns The entry decoded as text.
 */
function partOf(bytes: Uint8Array, name: string): string {
  const archive = unzipSync(bytes, { filter: (file) => file.name === name });
  const part = archive[name];
  if (part === undefined) throw new Error(`Missing part: ${name}`);
  return strFromU8(part);
}

describe('font decorations', () => {
  it('writes italic, underline, and strikethrough into the archive', async () => {
    const bytes = await writeWorkbook(decoratedWorkbook());
    const styles = partOf(bytes, 'xl/styles.xml');

    expect(styles).toContain('<i/>');
    expect(styles).toContain('<u/>');
    expect(styles).toContain('<strike/>');
  });

  it('reads them back into the model', async () => {
    const { model } = await readWorkbook(await writeWorkbook(decoratedWorkbook()));
    const sheet = model.sheets[0]!;
    const fontOf = (key: string): Record<string, unknown> =>
      (model.styles.cellXfs[sheet.cells.get(key)?.s ?? 0]?.font ?? {}) as Record<string, unknown>;

    expect(fontOf('A1')).toMatchObject({ italic: true });
    expect(fontOf('B1')).toMatchObject({ underline: true });
    expect(fontOf('C1')).toMatchObject({ strike: true });
    expect(fontOf('D1')).toMatchObject({ bold: true, italic: true });
    expect(fontOf('E1').italic).toBeUndefined();
  });

  it('keeps a decorated style distinct from the same style undecorated', async () => {
    const { model } = await readWorkbook(await writeWorkbook(decoratedWorkbook()));
    const sheet = model.sheets[0]!;

    expect(sheet.cells.get('D1')?.s).not.toBe(sheet.cells.get('E1')?.s);
    expect(model.styles.cellXfs).toHaveLength(new Set(model.styles.cellXfs.map((style) => JSON.stringify(style))).size);
  });

  it('survives a second round trip without drift', async () => {
    const first = await readWorkbook(await writeWorkbook(decoratedWorkbook()));
    const second = await readWorkbook(await writeWorkbook(first.model));
    const styleOf = (model: WorkbookModel, key: string): string =>
      JSON.stringify(model.styles.cellXfs[model.sheets[0]!.cells.get(key)?.s ?? 0]);

    for (const key of ['A1', 'B1', 'C1', 'D1', 'E1', 'A2']) {
      expect(styleOf(second.model, key)).toBe(styleOf(first.model, key));
    }
  });

  it('rewrites only the styles and the worksheet that carry a decoration', async () => {
    const written = await writeWorkbook(decoratedWorkbook());
    const patched = patchWorkbookArchive(written, { decorations: decorationPlan(decoratedWorkbook()) });
    expect(patched).toBeDefined();

    const before = unzipSync(written);
    const after = unzipSync(patched!);
    expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
    for (const [name, part] of Object.entries(before)) {
      if (name === 'xl/styles.xml' || name === 'xl/worksheets/sheet1.xml' || name === 'xl/workbook.xml') continue;
      expect(after[name]).toEqual(part);
    }
  });

  it('asks readers to recompute the formulas on open', async () => {
    const bytes = await writeWorkbook(decoratedWorkbook());
    expect(partOf(bytes, 'xl/workbook.xml')).toContain('<calcPr calcId="0" fullCalcOnLoad="1"/>');
  });

  it('does not report a degradation for decorations', async () => {
    const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
    await writeWorkbook(decoratedWorkbook(), { report });
    expect(report.degraded.map((finding) => finding.feature)).not.toContain('fontDecoration');
  });

  it('writes a decorated blank cell', async () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    applyStyleToRange(workbook, sheet, parseRange('C3')!, { font: { italic: true } });
    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.cells.get('C3')).toMatchObject({ t: 'z' });
    expect(model.styles.cellXfs[model.sheets[0]!.cells.get('C3')!.s!]?.font?.italic).toBe(true);
  });
});
