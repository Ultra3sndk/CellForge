/**
 * Exchange check against a workbook Excel itself wrote.
 *
 * The unit tests prove the writer and the reader agree with each other; this one
 * proves they agree with Excel, which is the only claim that matters. It starts
 * from a file produced by `tools/excel/make-fixture.ps1`, modifies it, and leaves
 * the result where `tools/excel/verify-roundtrip.ps1` can reopen it in Excel.
 *
 * The check is skipped when the fixture is absent, because producing it needs a
 * licensed Excel installation: `pnpm test` must stay runnable anywhere.
 */

import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { applyStyleToRange, parseRange, setCellValue, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

const sourcePath = fileURLToPath(new URL('../../../.cache/e2e/source.xlsx', import.meta.url));
const targetPath = fileURLToPath(new URL('../../../.cache/e2e/roundtrip.xlsx', import.meta.url));

const fixtureAvailable = existsSync(sourcePath);

/**
 * Reads the fixture Excel wrote.
 *
 * @returns The model read from the fixture.
 */
async function loadFixture(): Promise<WorkbookModel> {
  const { model } = await readWorkbook(new Uint8Array(readFileSync(sourcePath)), { id: 'workbook-e2e' });
  return model;
}

/**
 * Returns the style record a cell refers to.
 *
 * @param model Workbook owning the cell.
 * @param key A1 reference.
 * @returns The style record, or an empty object when the cell has none.
 */
function styleOf(model: WorkbookModel, key: string): Record<string, unknown> {
  const cell = model.sheets[0]!.cells.get(key);
  const style = model.styles.cellXfs[cell?.s ?? 0];
  return (style ?? {}) as Record<string, unknown>;
}

/**
 * Returns the fill colour of a cell as written.
 *
 * @param model Workbook owning the cell.
 * @param key A1 reference.
 * @returns The ARGB value, or an empty string when the cell has no fill.
 */
function fillOf(model: WorkbookModel, key: string): string {
  const fill = styleOf(model, key).fill as { fgColor?: string } | undefined;
  return String(fill?.fgColor ?? '');
}

describe.skipIf(!fixtureAvailable)('exchange with Excel', () => {
  it('reads the values, types, and formulas Excel wrote', async () => {
    const model = await loadFixture();
    const sheet = model.sheets[0]!;

    expect(sheet.name).toBe('Budget');
    expect(sheet.cells.get('A1')).toMatchObject({ t: 's', v: 'Poste' });
    expect(sheet.cells.get('B2')).toMatchObject({ t: 'n', v: 1250.5 });
    expect(sheet.cells.get('A6')).toMatchObject({ t: 'b', v: true });
    expect(sheet.cells.get('A7')).toMatchObject({ t: 'e', v: '#DIV/0!' });
    expect(sheet.cells.get('B4')).toMatchObject({ t: 'n', f: 'SUM(B2:B3)' });
    // A tab and accented characters inside a cell, which only survive an intact
    // UTF-8 and shared-strings path.
    expect(String(sheet.cells.get('C1')?.v)).toContain('\t');
    expect(String(sheet.cells.get('C1')?.v)).toMatch(/[éè]/);
  });

  it('reads the formatting Excel wrote', async () => {
    const model = await loadFixture();
    const sheet = model.sheets[0]!;

    expect(styleOf(model, 'A1').font).toMatchObject({ bold: true });
    expect(styleOf(model, 'A1').alignment).toMatchObject({ horizontal: 'center' });
    expect(fillOf(model, 'A1')).toContain('DCE6F1');
    expect(styleOf(model, 'C1').font).toMatchObject({ italic: true });
    expect(styleOf(model, 'A5').font).toMatchObject({ italic: true });
    expect(styleOf(model, 'C6').font).toMatchObject({ underline: true });
    expect(styleOf(model, 'D6').font).toMatchObject({ strike: true });
    // The invariant code, which is what the format stores whatever the interface
    // language is. The macOS fixture states it in that form because Excel for
    // Mac's AppleScript property takes it; the Windows script states the French
    // form through `NumberFormatLocal` and relies on Excel normalising it —
    // unverified, and this assertion is what would say so.
    expect(sheet.cells.get('B2')?.z).toBe('#,##0.00');
  });

  it('reads the layout Excel wrote', async () => {
    const model = await loadFixture();
    const sheet = model.sheets[0]!;
    const blank = sheet.cells.get('D2');

    expect(sheet.merges).toContainEqual(parseRange('A5:B5'));
    expect(sheet.panes.frozenRows).toBe(1);
    // Excel stores a column width through its own character metric, so the value
    // comes back a fraction off the one that was typed; a whole character is the
    // precision the format actually offers.
    expect(sheet.colWidths.get(0)).toBeCloseTo(22.6, 0);
    expect(sheet.rowHeights.get(0)).toBeCloseTo(28, 0);
    // A formatted empty cell: Excel keeps it, so the model must too.
    expect(blank).toMatchObject({ t: 'z' });
    expect(fillOf(model, 'D2')).toContain('FFFF00');
  });

  it('writes the modifications back without losing what it did not touch', async () => {
    const model = await loadFixture();
    const sheet = model.sheets[0]!;
    const existing = model.styles.cellXfs[sheet.cells.get('A2')?.s ?? 0] ?? {};

    // The edits a user makes with the phase 1 toolbar and the fill handle.
    setCellValue(sheet, 'A8', 'Ajout');
    setCellValue(sheet, 'B8', 42);
    setCellValue(sheet, 'B3', 400);
    applyStyleToRange(model, sheet, parseRange('A2')!, {
      ...existing,
      font: { ...(existing.font ?? {}), italic: true },
    });
    sheet.merges.push(parseRange('A10:B10')!);

    const bytes = await writeWorkbook(model);
    mkdirSync(fileURLToPath(new URL('../../../.cache/e2e', import.meta.url)), { recursive: true });
    writeFileSync(targetPath, bytes);

    const reloaded = (await readWorkbook(bytes, { id: 'workbook-e2e' })).model;
    const written = reloaded.sheets[0]!;

    expect(written.cells.get('A8')).toMatchObject({ t: 's', v: 'Ajout' });
    expect(written.cells.get('B8')).toMatchObject({ t: 'n', v: 42 });
    expect(written.cells.get('B3')).toMatchObject({ t: 'n', v: 400 });
    expect(written.cells.get('A1')).toMatchObject({ t: 's', v: 'Poste' });
    expect(styleOf(reloaded, 'A1').font).toMatchObject({ bold: true });
    expect(styleOf(reloaded, 'A1').alignment).toMatchObject({ horizontal: 'center' });
    expect(fillOf(reloaded, 'A1')).toContain('DCE6F1');
    expect(styleOf(reloaded, 'A2').font).toMatchObject({ italic: true });
    expect(styleOf(reloaded, 'C1').font).toMatchObject({ italic: true });
    expect(styleOf(reloaded, 'C6').font).toMatchObject({ underline: true });
    expect(styleOf(reloaded, 'D6').font).toMatchObject({ strike: true });
    expect(written.cells.get('D2')).toMatchObject({ t: 'z' });
    expect(fillOf(reloaded, 'D2')).toContain('FFFF00');
    expect(written.cells.get('B4')).toMatchObject({ t: 'n', f: 'SUM(B2:B3)' });
    expect(written.merges).toContainEqual(parseRange('A5:B5'));
    expect(written.merges).toContainEqual(parseRange('A10:B10'));
    expect(written.panes.frozenRows).toBe(1);
    expect(String(written.cells.get('C1')?.v)).toContain('\t');
  });
});
