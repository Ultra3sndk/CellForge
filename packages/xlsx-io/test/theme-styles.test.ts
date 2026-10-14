/**
 * Gradient fills, theme colours, double underline and super/subscript.
 *
 * These were reduced and reported; the model now carries them, so the tests hold
 * the whole loop: model → file → model → file, with the reference kept rather
 * than frozen to the value it resolved to, and nothing reported on the way.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  applyStyleToRange,
  createEmptyWorkbook,
  gradientFill,
  parseRange,
  setCellValue,
  themeFill,
  withFontThemeColor,
  type CellStyleModel,
  type WorkbookModel,
} from '@cellforge/model';
import { readWorkbook, writeWorkbook, type CompatibilityReport } from '@cellforge/xlsx-io';

function workbookWith(entries: readonly (readonly [string, CellStyleModel])[]): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
  const sheet = workbook.sheets[0]!;
  for (const [key, style] of entries) {
    setCellValue(sheet, key, key);
    applyStyleToRange(workbook, sheet, parseRange(key)!, style);
  }
  return workbook;
}

function styleOf(model: WorkbookModel, key: string): CellStyleModel {
  return model.styles.cellXfs[model.sheets[0]!.cells.get(key)?.s ?? 0] ?? {};
}

function partOf(bytes: Uint8Array, name: string): string {
  const part = unzipSync(bytes, { filter: (file) => file.name === name })[name];
  if (part === undefined) throw new Error(`Missing part: ${name}`);
  return strFromU8(part);
}

function flagged(report: CompatibilityReport): string[] {
  return [...report.degraded, ...report.dropped].map((finding) => finding.feature);
}

/** Round-trips twice and returns both reads, to prove the second pass is stable. */
async function twice(workbook: WorkbookModel) {
  const first = await writeWorkbook(workbook);
  const once = await readWorkbook(first);
  const second = await writeWorkbook(once.model);
  const again = await readWorkbook(second);
  return { first, second, once, again };
}

describe('font: double underline, superscript, subscript', () => {
  it('writes and rereads every underline style', async () => {
    const workbook = workbookWith([
      ['A1', { font: { underline: true } }],
      ['A2', { font: { underline: true, underlineStyle: 'double' } }],
      ['A3', { font: { underline: true, underlineStyle: 'singleAccounting' } }],
      ['A4', { font: { underline: true, underlineStyle: 'doubleAccounting' } }],
    ]);
    const { first, once, again } = await twice(workbook);
    const styles = partOf(first, 'xl/styles.xml');

    expect(styles).toContain('<u/>');
    expect(styles).toContain('<u val="double"/>');
    expect(styles).toContain('<u val="singleAccounting"/>');
    expect(styles).toContain('<u val="doubleAccounting"/>');
    expect(styleOf(once.model, 'A1').font).toMatchObject({ underline: true });
    expect(styleOf(once.model, 'A1').font?.underlineStyle).toBeUndefined();
    expect(styleOf(once.model, 'A2').font).toMatchObject({ underline: true, underlineStyle: 'double' });
    expect(styleOf(once.model, 'A3').font?.underlineStyle).toBe('singleAccounting');
    expect(styleOf(once.model, 'A4').font?.underlineStyle).toBe('doubleAccounting');
    expect(styleOf(again.model, 'A2').font).toEqual(styleOf(once.model, 'A2').font);
    expect(flagged(once.report)).toEqual(expect.not.arrayContaining(['fontAttributes']));
  });

  it('writes and rereads superscript and subscript, alone or with other marks', async () => {
    const workbook = workbookWith([
      ['A1', { font: { vertAlign: 'superscript' } }],
      ['A2', { font: { vertAlign: 'subscript', bold: true, italic: true, color: 'FF112233' } }],
      ['A3', { font: { vertAlign: 'superscript', underline: true, underlineStyle: 'double', strike: true } }],
    ]);
    const { first, once, again } = await twice(workbook);

    expect(partOf(first, 'xl/styles.xml')).toContain('<vertAlign val="superscript"/>');
    expect(partOf(first, 'xl/styles.xml')).toContain('<vertAlign val="subscript"/>');
    expect(styleOf(once.model, 'A1').font).toMatchObject({ vertAlign: 'superscript' });
    expect(styleOf(once.model, 'A2').font).toMatchObject({
      vertAlign: 'subscript',
      bold: true,
      italic: true,
      color: 'FF112233',
    });
    expect(styleOf(once.model, 'A3').font).toMatchObject({
      vertAlign: 'superscript',
      underline: true,
      underlineStyle: 'double',
      strike: true,
    });
    for (const key of ['A1', 'A2', 'A3']) expect(styleOf(again.model, key)).toEqual(styleOf(once.model, key));
  });

  it('writes font children in schema order, so strict readers accept the part', async () => {
    const workbook = workbookWith([['A1', { font: { vertAlign: 'superscript', size: 9, name: 'Arial', italic: true } }]]);
    const styles = partOf(await writeWorkbook(workbook), 'xl/styles.xml');
    const font = /<font><i\/>.*?<\/font>/.exec(styles)?.[0] ?? '';

    expect(font.indexOf('<vertAlign')).toBeGreaterThan(font.indexOf('<i/>'));
    expect(font.indexOf('<vertAlign')).toBeLessThan(font.indexOf('<sz'));
  });
});

describe('theme colours', () => {
  it('keeps the reference, not the frozen value, on a font', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
    const font = withFontThemeColor(workbook, { bold: true }, { theme: 5, tint: -0.25 });
    expect(font.color).toBeDefined();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'x');
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { font });

    const { first, once, again } = await twice(workbook);

    expect(partOf(first, 'xl/styles.xml')).toContain('<color theme="5" tint="-0.25"/>');
    expect(styleOf(once.model, 'A1').font).toMatchObject({ bold: true, colorTheme: { theme: 5, tint: -0.25 }, color: font.color });
    expect(styleOf(again.model, 'A1').font).toEqual(styleOf(once.model, 'A1').font);
    expect(flagged(once.report)).not.toContain('themeColors');
  });

  it('keeps a themed solid fill, and a themed pattern fill', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'a');
    setCellValue(sheet, 'A2', 'b');
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { fill: themeFill(workbook, { theme: 4, tint: 0.8 }) });
    applyStyleToRange(workbook, sheet, parseRange('A2')!, {
      fill: { pattern: 'lightUp', fgColor: 'FF4472C4', fgTheme: { theme: 4 }, bgColor: 'FFFFFFFF', bgTheme: { theme: 0 } },
    });

    const { first, once, again } = await twice(workbook);
    const styles = partOf(first, 'xl/styles.xml');

    expect(styles).toContain('<fgColor theme="4" tint="0.8"/>');
    expect(styles).toContain('<patternFill patternType="lightUp"><fgColor theme="4"/><bgColor theme="0"/></patternFill>');
    expect(styleOf(once.model, 'A1').fill).toMatchObject({ pattern: 'solid', fgTheme: { theme: 4, tint: 0.8 } });
    // Accent 1 at 80 % lighter: within a rounding step of Excel's own D9E1F2.
    const lightBlue = styleOf(once.model, 'A1').fill?.fgColor ?? '';
    for (const [offset, expected] of [[2, 0xd9], [4, 0xe1], [6, 0xf2]] as const) {
      expect(Math.abs(parseInt(lightBlue.slice(offset, offset + 2), 16) - expected)).toBeLessThanOrEqual(2);
    }
    expect(styleOf(once.model, 'A2').fill).toMatchObject({
      pattern: 'lightUp',
      fgTheme: { theme: 4 },
      bgTheme: { theme: 0 },
    });
    expect(styleOf(again.model, 'A1')).toEqual(styleOf(once.model, 'A1'));
    expect(styleOf(again.model, 'A2')).toEqual(styleOf(once.model, 'A2'));
  });

  it('keeps themed border colours, thin and exotic alike', async () => {
    const workbook = workbookWith([
      [
        'A1',
        {
          border: {
            top: { style: 'thin', color: 'FF4472C4', colorTheme: { theme: 4 } },
            bottom: { style: 'dashed', color: 'FFED7D31', colorTheme: { theme: 5, tint: 0.4 } },
          },
        },
      ],
    ]);
    const { first, once } = await twice(workbook);

    expect(partOf(first, 'xl/styles.xml')).toContain('<top style="thin"><color theme="4"/></top>');
    expect(styleOf(once.model, 'A1').border?.top).toMatchObject({ style: 'thin', colorTheme: { theme: 4 } });
    expect(styleOf(once.model, 'A1').border?.bottom).toMatchObject({
      style: 'dashed',
      colorTheme: { theme: 5, tint: 0.4 },
    });
  });

  it('resolves against the theme the file ships, not Office’s', async () => {
    const workbook = workbookWith([['A1', { font: { colorTheme: { theme: 4 }, color: 'FF4472C4', bold: true } }]]);
    const bytes = await writeWorkbook(workbook);
    const archive = unzipSync(bytes);
    const theme = strFromU8(archive['xl/theme/theme1.xml']!);
    expect(theme).toContain('4472C4');
    archive['xl/theme/theme1.xml'] = strToU8(theme.replace('4472C4', '112233'));

    const { model } = await readWorkbook(zipSync(archive));

    expect(model.themePalette?.[4]).toBe('FF112233');
    expect(styleOf(model, 'A1').font).toMatchObject({ colorTheme: { theme: 4 }, color: 'FF112233' });
  });
});

describe('gradient fills', () => {
  it('writes and rereads a linear gradient with a theme stop', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'g');
    const fill = gradientFill(workbook, {
      degree: 90,
      stops: [
        { position: 1, theme: { theme: 4, tint: 0.4 } },
        { position: 0, color: 'FFFFFFFF' },
      ],
    });
    // Stops come out sorted, the first one doubles as the flat colour.
    expect(fill.gradient?.stops.map((stop) => stop.position)).toEqual([0, 1]);
    expect(fill.fgColor).toBe('FFFFFFFF');
    applyStyleToRange(workbook, sheet, parseRange('A1')!, { fill });

    const { first, once, again } = await twice(workbook);

    expect(partOf(first, 'xl/styles.xml')).toContain(
      '<gradientFill degree="90"><stop position="0"><color rgb="FFFFFFFF"/></stop>' +
        '<stop position="1"><color theme="4" tint="0.4"/></stop></gradientFill>',
    );
    expect(styleOf(once.model, 'A1').fill?.gradient).toMatchObject({
      degree: 90,
      stops: [
        { position: 0, color: 'FFFFFFFF' },
        { position: 1, theme: { theme: 4, tint: 0.4 } },
      ],
    });
    expect(styleOf(again.model, 'A1')).toEqual(styleOf(once.model, 'A1'));
    expect(flagged(once.report)).not.toContain('gradientFills');
  });

  it('writes and rereads a path gradient', async () => {
    const workbook = workbookWith([
      [
        'A1',
        {
          fill: {
            fgColor: 'FFFF0000',
            gradient: {
              type: 'path',
              left: 0.5,
              right: 0.5,
              top: 0.5,
              bottom: 0.5,
              stops: [
                { position: 0, color: 'FFFF0000' },
                { position: 1, color: 'FF0000FF' },
              ],
            },
          },
        },
      ],
    ]);
    const { first, once } = await twice(workbook);

    expect(partOf(first, 'xl/styles.xml')).toContain('<gradientFill type="path" left="0.5" right="0.5" top="0.5" bottom="0.5">');
    expect(styleOf(once.model, 'A1').fill?.gradient).toMatchObject({ type: 'path', left: 0.5, bottom: 0.5 });
  });

  it('keeps a gradient on an empty formatted cell', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
    const sheet = workbook.sheets[0]!;
    const fill = gradientFill(workbook, {
      stops: [
        { position: 0, color: 'FF00FF00' },
        { position: 1, color: 'FF000000' },
      ],
    });
    applyStyleToRange(workbook, sheet, parseRange('B2')!, { fill });

    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(styleOf(model, 'B2').fill?.gradient?.stops).toHaveLength(2);
  });
});

describe('everything on one cell', () => {
  it('composes font, fill, border and alignment extras', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 'x');
    const style: CellStyleModel = {
      font: {
        ...withFontThemeColor(workbook, { italic: true, underline: true, underlineStyle: 'double', vertAlign: 'subscript' }, { theme: 0 }),
      },
      fill: themeFill(workbook, { theme: 3 }),
      border: { left: { style: 'double', color: 'FF4472C4', colorTheme: { theme: 4 } } },
      alignment: { horizontal: 'justify', indent: 1 },
    };
    applyStyleToRange(workbook, sheet, parseRange('A1')!, style);

    const { once, again } = await twice(workbook);

    // The library adds the default font name and size; everything stated survives.
    expect(styleOf(once.model, 'A1')).toMatchObject(style);
    expect(styleOf(again.model, 'A1')).toEqual(styleOf(once.model, 'A1'));
  });
});
