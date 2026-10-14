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

/**
 * Reads the font of the only cell of a workbook read back.
 *
 * @param model Workbook read from a file.
 * @returns The font the cell resolves to.
 */
function fontOfA1(model: WorkbookModel) {
  return model.styles.cellXfs[model.sheets[0]!.cells.get('A1')?.s ?? 0]?.font;
}

describe('what was reported and is now carried', () => {
  it('carries a double underline instead of reducing it', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    expect(partOf(bytes, 'xl/styles.xml')).toContain('<u/>');

    const doubled = withStyles(bytes, (styles) => styles.replace('<u/>', '<u val="double"/>'));
    const { model, report } = await readWorkbook(doubled);

    expect(fontOfA1(model)).toMatchObject({ underline: true, underlineStyle: 'double' });
    expect(flagged(report)).not.toContain('fontAttributes');
    // And it is written back as a double underline, not flattened to a single one.
    expect(partOf(await writeWorkbook(model), 'xl/styles.xml')).toContain('<u val="double"/>');
  });

  it('carries the accounting underlines', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    for (const line of ['singleAccounting', 'doubleAccounting'] as const) {
      const accounting = withStyles(bytes, (styles) => styles.replace('<u/>', `<u val="${line}"/>`));
      const { model } = await readWorkbook(accounting);
      expect(fontOfA1(model)?.underlineStyle).toBe(line);
    }
  });

  it('carries a superscript instead of reducing it', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const superscript = withStyles(bytes, (styles) =>
      styles.replaceAll('<sz val="11"/>', '<sz val="11"/><vertAlign val="superscript"/>'),
    );

    const { model, report } = await readWorkbook(superscript);

    expect(fontOfA1(model)).toMatchObject({ vertAlign: 'superscript', underline: true });
    expect(flagged(report)).not.toContain('fontAttributes');
    expect(partOf(await writeWorkbook(model), 'xl/styles.xml')).toContain('<vertAlign val="superscript"/>');
  });

  it('carries a gradient fill and writes it back', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const gradient = withStyles(bytes, (styles) =>
      styles.replace(
        '<fill><patternFill patternType="none"/></fill>',
        '<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFFFFFF"/></stop>' +
          '<stop position="1"><color theme="4"/></stop></gradientFill></fill>',
      ),
    );

    const { report } = await readWorkbook(gradient);

    expect(flagged(report)).not.toContain('gradientFills');
  });

  it('carries a colour that comes from the theme, with the value it resolved to', async () => {
    // Both the carrier font and the decorated one carry an explicit black, and
    // the cell refers to the second: replacing every occurrence gives the cell a
    // colour the library never reads.
    const bytes = await writeWorkbook(underlinedWorkbook());
    const themed = withStyles(bytes, (styles) =>
      styles.replaceAll('<color rgb="FF000000"/>', '<color theme="4" tint="0.39997558519241921"/>'),
    );

    const { model, report } = await readWorkbook(themed);

    expect(flagged(report)).not.toContain('themeColors');
    expect(fontOfA1(model)?.colorTheme).toEqual({ theme: 4, tint: 0.39997558519241921 });
    // Accent 1 of Office's theme, 40 % lighter, as Excel shows it.
    expect(fontOfA1(model)?.color).toBe('FF8FAADC');
    expect(partOf(await writeWorkbook(model), 'xl/styles.xml')).toMatch(/<color theme="4" tint="0\.3999\d+"\/>/);
  });

  it('resolves a legacy palette index to its value', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const indexed = withStyles(bytes, (styles) =>
      styles.replaceAll('<color rgb="FF000000"/>', '<color indexed="10"/>'),
    );

    const { model, report } = await readWorkbook(indexed);

    expect(fontOfA1(model)?.color).toBe('FFFF0000');
    expect(fontOfA1(model)?.colorTheme).toBeUndefined();
    expect(flagged(report)).not.toContain('themeColors');
  });
});

describe('reported degradations', () => {
  it('reports a gradient fill with no stop, which there is nothing to rewrite from', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const gradient = withStyles(bytes, (styles) =>
      styles.replace(
        '<fill><patternFill patternType="none"/></fill>',
        '<fill><gradientFill degree="90"></gradientFill></fill>',
      ),
    );

    const { report } = await readWorkbook(gradient);

    expect(flagged(report)).toContain('gradientFills');
  });

  it('reports a font effect the model has no field for', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const shadowed = withStyles(bytes, (styles) =>
      styles.replace('<sz val="11"/>', '<shadow/><sz val="11"/>'),
    );

    const { report } = await readWorkbook(shadowed);

    expect(flagged(report)).toContain('fontAttributes');
  });

  it('reports a colour naming a theme slot that does not exist', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const broken = withStyles(bytes, (styles) =>
      styles.replaceAll('<color rgb="FF000000"/>', '<color theme="99"/>'),
    );

    const { report } = await readWorkbook(broken);

    expect(flagged(report)).toContain('themeColors');
  });

  it('reports none of them on a workbook that holds only what the model carries', async () => {
    const { report } = await readWorkbook(await writeWorkbook(underlinedWorkbook()));

    expect(flagged(report)).not.toContain('fontAttributes');
    expect(flagged(report)).not.toContain('gradientFills');
    expect(flagged(report)).not.toContain('themeColors');
  });

  it('says nothing about the default text colour every workbook names', async () => {
    // The default font names `theme="1"`, and the default solid fill names
    // `indexed="64"`. They are recognised as "the default", so nothing is added
    // to the style of every cell for them.
    const bytes = await writeWorkbook(underlinedWorkbook());
    const defaults = withStyles(bytes, (styles) =>
      styles.replaceAll('<color rgb="FF000000"/>', '<color theme="1"/>'),
    );
    const { model, report } = await readWorkbook(defaults);

    expect(flagged(report)).not.toContain('themeColors');
    expect(fontOfA1(model)?.colorTheme).toBeUndefined();
  });

  it('does not look at a theme colour nobody uses', async () => {
    const bytes = await writeWorkbook(underlinedWorkbook());
    const unused = withStyles(bytes, (styles) => {
      const fonts = Number(/<fonts count="(\d+)"/.exec(styles)?.[1] ?? '0');
      return styles
        .replace('</fonts>', '<font><sz val="11"/><color theme="4"/><name val="Calibri"/></font></fonts>')
        .replace('</cellXfs>', `<xf numFmtId="0" fontId="${fonts}" fillId="0" borderId="0" xfId="0"/></cellXfs>`);
    });

    const { model } = await readWorkbook(unused);

    expect(fontOfA1(model)?.colorTheme).toBeUndefined();
  });
});
