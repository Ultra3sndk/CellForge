/**
 * What the model cannot carry must be reported, never dropped in silence.
 *
 * The project's promise is not that everything is preserved, but that nothing is
 * lost without a word. These tests feed the reader files that hold a feature the
 * model has no field for, and hold it to that promise. The files are built by
 * rewriting a part of a workbook this project wrote, which is the cheapest way
 * to say "here is what Excel would hand us".
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  applyStyleToRange,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import { readWorkbook, writeWorkbook, type CompatibilityReport } from '@cellforge/xlsx-io';

import { partOf } from './support/archive.js';

/**
 * Builds a workbook holding one underlined cell.
 *
 * @returns A populated workbook.
 */
function underlinedWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook();
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'souligné');
  applyStyleToRange(workbook, sheet, parseRange('A1')!, { font: { underline: true } });
  return workbook;
}

/**
 * Rewrites `xl/styles.xml` inside a written archive.
 *
 * @param bytes Archive to edit.
 * @param mutate Transformation applied to the styles part.
 * @returns The edited archive.
 */
function withStyles(bytes: Uint8Array, mutate: (styles: string) => string): Uint8Array {
  const archive = unzipSync(bytes);
  const styles = archive['xl/styles.xml'];
  if (styles === undefined) throw new Error('Missing part: xl/styles.xml');
  archive['xl/styles.xml'] = strToU8(mutate(strFromU8(styles)));
  return zipSync(archive);
}

/**
 * Lists the features a report flags as lost or reduced.
 *
 * @param report Report to read.
 * @returns One identifier per finding.
 */
function flagged(report: CompatibilityReport): string[] {
  return [...report.degraded, ...report.dropped].map((finding) => finding.feature);
}

describe('reported degradations', () => {
  it('reports a double underline, which the model cannot hold', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    expect(partOf(bytes, 'xl/styles.xml')).toContain('<u/>');

    const doubled = withStyles(bytes, (styles) => styles.replace('<u/>', '<u val="double"/>'));
    const { report } = await readWorkbook(doubled);

    expect(flagged(report)).toContain('fontAttributes');
  });

  it('reports a superscript, which the model cannot hold', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const superscript = withStyles(bytes, (styles) =>
      styles.replace('<sz val="11"/>', '<sz val="11"/><vertAlign val="superscript"/>'),
    );

    const { report } = await readWorkbook(superscript);

    expect(flagged(report)).toContain('fontAttributes');
  });

  it('reports a gradient fill, which this layer cannot rewrite', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const gradient = withStyles(bytes, (styles) =>
      styles.replace(
        '<fill><patternFill patternType="none"/></fill>',
        '<fill><gradientFill><stop position="0"><color rgb="FFFFFFFF"/></stop></gradientFill></fill>',
      ),
    );

    const { report } = await readWorkbook(gradient);

    expect(flagged(report)).toContain('gradientFills');
  });

  it('reports neither on a workbook that holds only what the model carries', async () => {
    const { report } = await readWorkbook(await writeWorkbook(underlinedWorkbook()));

    expect(flagged(report)).not.toContain('fontAttributes');
    expect(flagged(report)).not.toContain('gradientFills');
  });

  it('keeps the single underline it can carry while reporting the one it cannot', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const mixed = withStyles(bytes, (styles) => styles.replace('<u/>', '<u val="double"/>'));

    const { model, report } = await readWorkbook(mixed);
    const cell = model.sheets[0]!.cells.get('A1');
    const style = model.styles.cellXfs[cell?.s ?? 0];

    expect(style?.font?.underline).toBe(true);
    expect(flagged(report)).toContain('fontAttributes');
  });

  it('reports a colour that comes from the theme', async () => {
    // Both the carrier font and the decorated one carry an explicit black, and
    // the cell refers to the second: replacing every occurrence is what gives the
    // cell a colour the model cannot hold. A theme colour has no hexadecimal
    // value to fall back on.
    const bytes = await writeWorkbook(underlinedWorkbook());
    const themed = withStyles(bytes, (styles) =>
      styles.replaceAll('<color rgb="FF000000"/>', '<color theme="4"/>'),
    );

    const { model, report } = await readWorkbook(themed);

    expect(flagged(report)).toContain('themeColors');
    expect(model.styles.cellXfs[model.sheets[0]!.cells.get('A1')?.s ?? 0]?.font?.color).toBeUndefined();
  });

  it('says nothing about a theme colour nobody uses', async () => {
    // The default font of nearly every workbook names `theme="1"`, and the
    // default solid fill names `indexed="64"`. Reporting those would fire on
    // almost every file, which is how a warning stops meaning anything.
    const { report } = await readWorkbook(await writeWorkbook(underlinedWorkbook()));

    expect(flagged(report)).not.toContain('themeColors');
  });

  it('reports a theme colour only for the formats a cell uses', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    // A font nobody refers to, and a format nobody uses: both hold a colour the
    // model cannot carry, and reporting either would be a warning about a cell
    // that does not exist.
    const unused = withStyles(bytes, (styles) => {
      const fonts = Number(/<fonts count="(\d+)"/.exec(styles)?.[1] ?? '0');
      return styles
        .replace('</fonts>', '<font><sz val="11"/><color theme="4"/><name val="Calibri"/></font></fonts>')
        .replace('</cellXfs>', `<xf numFmtId="0" fontId="${fonts}" fillId="0" borderId="0" xfId="0"/></cellXfs>`);
    });

    const { report } = await readWorkbook(unused);

    expect(flagged(report)).not.toContain('themeColors');
  });
});
