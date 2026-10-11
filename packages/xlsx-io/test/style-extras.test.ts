/**
 * The style parts `xlsx-format` refuses.
 *
 * The library carries fonts, flat fills, thin and medium borders, three
 * horizontal alignments, and three vertical ones. Everything else is written and
 * read by the home-made OOXML layer, and these tests hold that layer to the
 * promise the project is built on: what the model holds is what the file holds,
 * or else the report says so.
 */

import { strFromU8, strToU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  applyStyleToRange,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
  type CellStyleModel,
  type WorkbookModel,
} from '@cellforge/model';
import {
  patchWorkbookArchive,
  readWorkbook,
  sheetPartPaths,
  styleExtrasPlan,
  writeWorkbook,
  type CompatibilityReport,
} from '@cellforge/xlsx-io';

/** Border mixing four line styles the library would reduce to a thin trait. */
const RUNE_BORDER: CellStyleModel = {
  border: {
    top: { style: 'dashed', color: 'FFFF0000' },
    right: { style: 'dotted' },
    bottom: { style: 'double', color: 'FF0000FF' },
    left: { style: 'thick' },
  },
};

/** A diagonal edge, which the library never writes at all. */
const DIAGONAL_BORDER: CellStyleModel = {
  border: { diagonal: { style: 'thin', color: 'FF00FF00' }, diagonalUp: true, diagonalDown: true },
};

/** A pattern fill, which the library reduces to a flat colour. */
const PATTERN_FILL: CellStyleModel = {
  fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' },
};

/** Alignment attributes the library drops one by one. */
const EXOTIC_ALIGNMENT: CellStyleModel = {
  alignment: {
    horizontal: 'justify',
    vertical: 'distributed',
    textRotation: 45,
    indent: 2,
    shrinkToFit: true,
    readingOrder: 2,
  },
};

/** All four axes on one cell, to prove the two patches compose. */
const EVERYTHING: CellStyleModel = {
  font: { bold: true, italic: true },
  fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' },
  border: { top: { style: 'dashed' }, diagonal: { style: 'thin' }, diagonalDown: true },
  alignment: { horizontal: 'justify', textRotation: 30 },
};

/** Styles the library carries on its own, kept as a regression guard. */
const LIBRARY_STYLE: CellStyleModel = {
  font: { name: 'Arial', size: 12, bold: true, color: 'FF000000' },
  fill: { pattern: 'solid', fgColor: 'FFFFFF00' },
  border: { top: { style: 'thin' }, left: { style: 'medium' } },
  alignment: { horizontal: 'center', vertical: 'middle', wrapText: true },
};

/**
 * Builds a workbook holding one styled cell per entry.
 *
 * @param entries Cell reference and style pairs.
 * @returns A populated workbook.
 */
function workbookWithStyles(entries: readonly (readonly [string, CellStyleModel])[]): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Styles' });
  const sheet = workbook.sheets[0]!;
  for (const [key, style] of entries) {
    setCellValue(sheet, key, key);
    applyStyleToRange(workbook, sheet, parseRange(key)!, style);
  }
  return workbook;
}

/**
 * Reads the model style of one cell.
 *
 * @param model Workbook to read.
 * @param key A1 reference.
 * @returns The style record the cell refers to.
 */
function styleOf(model: WorkbookModel, key: string): CellStyleModel {
  return model.styles.cellXfs[model.sheets[0]!.cells.get(key)?.s ?? 0] ?? {};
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

/**
 * Creates an empty report.
 *
 * @returns A report with no finding.
 */
function blankReport(): CompatibilityReport {
  return { preserved: [], degraded: [], dropped: [], parts: [] };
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

describe('style extras', () => {
  it('writes every border line style, not just thin and medium', async () => {
    const bytes = await writeWorkbook(workbookWithStyles([['A1', RUNE_BORDER]]));
    const styles = partOf(bytes, 'xl/styles.xml');

    expect(styles).toContain('<top style="dashed">');
    expect(styles).toContain('<right style="dotted"/>');
    expect(styles).toContain('<bottom style="double">');
    expect(styles).toContain('<left style="thick"/>');
  });

  it('carries those borders through a round trip', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithStyles([['A1', RUNE_BORDER]])));

    expect(styleOf(model, 'A1').border).toMatchObject({
      top: { style: 'dashed', color: 'FFFF0000' },
      right: { style: 'dotted' },
      bottom: { style: 'double', color: 'FF0000FF' },
      left: { style: 'thick' },
    });
  });

  it('writes a diagonal border with its direction', async () => {
    const bytes = await writeWorkbook(workbookWithStyles([['A1', DIAGONAL_BORDER]]));
    const styles = partOf(bytes, 'xl/styles.xml');

    expect(styles).toContain('diagonalUp="1"');
    expect(styles).toContain('diagonalDown="1"');
    expect(styles).toContain('<diagonal style="thin">');
  });

  it('carries the diagonal and both its directions through a round trip', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithStyles([['A1', DIAGONAL_BORDER]])));

    expect(styleOf(model, 'A1').border).toMatchObject({
      diagonal: { style: 'thin', color: 'FF00FF00' },
      diagonalUp: true,
      diagonalDown: true,
    });
  });

  it('carries a diagonal edge that states no direction', async () => {
    // Excel draws the diagonal only when one of the two directions is set, so the
    // library drops an edge that has neither — and a model can hold one. It is
    // written by this layer, because a statement the file had is not the writer's
    // to throw away: the fuzz harness compares the drawn workbook with the one
    // that comes back, and this is one of the three differences that comparison
    // found.
    const edge: CellStyleModel = { border: { diagonal: { style: 'medium', color: 'FF123456' } } };
    const bytes = await writeWorkbook(workbookWithStyles([['A1', edge]]));
    const { model } = await readWorkbook(bytes);
    const styles = partOf(bytes, 'xl/styles.xml');

    expect(styles).toContain('<diagonal style="medium">');
    expect(styleOf(model, 'A1').border?.diagonal?.style).toBe('medium');
  });

  it('writes a pattern fill with both of its colours', async () => {
    const bytes = await writeWorkbook(workbookWithStyles([['A1', PATTERN_FILL]]));
    const styles = partOf(bytes, 'xl/styles.xml');

    expect(styles).toContain('patternType="darkGray"');
    expect(styles).toContain('<fgColor rgb="FF808080"/>');
    expect(styles).toContain('<bgColor rgb="FFFFFFFF"/>');
  });

  it('carries a pattern fill through a round trip', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithStyles([['A1', PATTERN_FILL]])));

    expect(styleOf(model, 'A1').fill).toEqual({
      pattern: 'darkGray',
      fgColor: 'FF808080',
      bgColor: 'FFFFFFFF',
    });
  });

  it('writes the alignment attributes the library ignores', async () => {
    const bytes = await writeWorkbook(workbookWithStyles([['A1', EXOTIC_ALIGNMENT]]));
    const styles = partOf(bytes, 'xl/styles.xml');

    expect(styles).toContain('horizontal="justify"');
    expect(styles).toContain('vertical="distributed"');
    expect(styles).toContain('textRotation="45"');
    expect(styles).toContain('indent="2"');
    expect(styles).toContain('shrinkToFit="1"');
    expect(styles).toContain('readingOrder="2"');
  });

  it('carries those alignment attributes through a round trip', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithStyles([['A1', EXOTIC_ALIGNMENT]])));

    expect(styleOf(model, 'A1').alignment).toEqual({
      horizontal: 'justify',
      vertical: 'distributed',
      textRotation: 45,
      indent: 2,
      shrinkToFit: true,
      readingOrder: 2,
    });
  });

  it('keeps every axis of a cell that uses all of them', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithStyles([['A1', EVERYTHING]])));
    const style = styleOf(model, 'A1');

    expect(style.font).toMatchObject({ bold: true, italic: true });
    expect(style.fill).toMatchObject({ pattern: 'darkGray' });
    expect(style.border).toMatchObject({ top: { style: 'dashed' }, diagonalDown: true });
    expect(style.alignment).toMatchObject({ horizontal: 'justify', textRotation: 30 });
  });

  it('keeps an empty cell whose only style is a pattern fill', async () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    applyStyleToRange(workbook, sheet, parseRange('C3')!, PATTERN_FILL);

    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.cells.get('C3')).toMatchObject({ t: 'z' });
    expect(styleOf(model, 'C3').fill).toMatchObject({ pattern: 'darkGray', bgColor: 'FFFFFFFF' });
  });

  it('keeps an empty cell whose only style is an exotic alignment', async () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    applyStyleToRange(workbook, sheet, parseRange('D4')!, { alignment: { horizontal: 'distributed' } });

    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.cells.get('D4')).toMatchObject({ t: 'z' });
    expect(styleOf(model, 'D4').alignment).toEqual({ horizontal: 'distributed' });
  });

  it('gives two cells with the same extras the same format record', async () => {
    const workbook = workbookWithStyles([
      ['A1', RUNE_BORDER],
      ['B2', RUNE_BORDER],
    ]);
    const { model } = await readWorkbook(await writeWorkbook(workbook));

    expect(model.sheets[0]!.cells.get('A1')?.s).toBe(model.sheets[0]!.cells.get('B2')?.s);
    expect(model.styles.cellXfs).toHaveLength(
      new Set(model.styles.cellXfs.map((style) => JSON.stringify(style))).size,
    );
  });

  it('leaves the styles the library carries alone', async () => {
    const { model } = await readWorkbook(await writeWorkbook(workbookWithStyles([['A1', LIBRARY_STYLE]])));
    const style = styleOf(model, 'A1');

    expect(style.font).toMatchObject({ name: 'Arial', size: 12, bold: true });
    expect(style.fill).toMatchObject({ pattern: 'solid', fgColor: 'FFFFFF00' });
    expect(style.border).toMatchObject({ top: { style: 'thin' }, left: { style: 'medium' } });
    expect(style.alignment).toMatchObject({ horizontal: 'center', vertical: 'middle', wrapText: true });
  });

  it('reports no degradation for the parts it now carries', async () => {
    const writeReport = blankReport();
    const bytes = await writeWorkbook(
      workbookWithStyles([
        ['A1', RUNE_BORDER],
        ['B1', DIAGONAL_BORDER],
        ['C1', PATTERN_FILL],
        ['D1', EXOTIC_ALIGNMENT],
      ]),
      { report: writeReport },
    );
    const { report } = await readWorkbook(bytes);

    for (const feature of ['fillPatterns', 'borderStyles', 'alignment', 'cellStyles']) {
      expect(flagged(writeReport)).not.toContain(feature);
      expect(flagged(report)).not.toContain(feature);
    }
  });

  it('rewrites only the styles and the worksheet a style extra concerns', async () => {
    const workbook = workbookWithStyles([['A1', PATTERN_FILL]]);
    const written = await writeWorkbook(workbook);
    const patched = patchWorkbookArchive(written, { styleExtras: styleExtrasPlan(workbook) });
    expect(patched).toBeDefined();

    const before = unzipSync(written);
    const after = unzipSync(patched!);
    expect(Object.keys(after).sort()).toEqual(Object.keys(before).sort());
    for (const [name, part] of Object.entries(before)) {
      if (name === 'xl/styles.xml' || name === 'xl/worksheets/sheet1.xml') continue;
      expect(after[name]).toEqual(part);
    }
  });

  it('asks for no patch when every style is one the library carries', async () => {
    expect(styleExtrasPlan(workbookWithStyles([['A1', LIBRARY_STYLE]])).size).toBe(0);
  });

  it('survives three consecutive round trips without drift', async () => {
    const entries = [
      ['A1', RUNE_BORDER],
      ['B1', DIAGONAL_BORDER],
      ['C1', PATTERN_FILL],
      ['D1', EXOTIC_ALIGNMENT],
      ['E1', EVERYTHING],
      ['F1', LIBRARY_STYLE],
    ] as const;

    const first = await readWorkbook(await writeWorkbook(workbookWithStyles(entries)));
    const second = await readWorkbook(await writeWorkbook(first.model));
    const third = await readWorkbook(await writeWorkbook(second.model));

    for (const [key] of entries) {
      expect(styleOf(second.model, key)).toEqual(styleOf(first.model, key));
      expect(styleOf(third.model, key)).toEqual(styleOf(second.model, key));
    }
  });
});

describe('worksheet part mapping', () => {
  it('follows the relationships instead of the part numbers', () => {
    const encode = (text: string): Uint8Array => strToU8(text);
    const archive: Record<string, Uint8Array> = {
      'xl/workbook.xml': encode(
        '<workbook><sheets><sheet name="Second" sheetId="1" r:id="rId2"/><sheet name="First" sheetId="2" r:id="rId1"/></sheets></workbook>',
      ),
      'xl/_rels/workbook.xml.rels': encode(
        '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>',
      ),
      'xl/worksheets/sheet1.xml': encode('<worksheet/>'),
      'xl/worksheets/sheet2.xml': encode('<worksheet/>'),
    };

    expect(sheetPartPaths(archive)).toEqual(['xl/worksheets/sheet2.xml', 'xl/worksheets/sheet1.xml']);
  });

  it('falls back to the part numbering when the relationships are missing', () => {
    const encode = (text: string): Uint8Array => strToU8(text);
    const archive: Record<string, Uint8Array> = {
      'xl/worksheets/sheet2.xml': encode('<worksheet/>'),
      'xl/worksheets/sheet1.xml': encode('<worksheet/>'),
    };

    expect(sheetPartPaths(archive)).toEqual(['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']);
  });

  it('resolves an absolute relationship target', () => {
    const encode = (text: string): Uint8Array => strToU8(text);
    const archive: Record<string, Uint8Array> = {
      'xl/workbook.xml': encode('<workbook><sheets><sheet name="Only" sheetId="1" r:id="rId1"/></sheets></workbook>'),
      'xl/_rels/workbook.xml.rels': encode(
        '<Relationships><Relationship Id="rId1" Target="/xl/worksheets/sheet1.xml"/></Relationships>',
      ),
      'xl/worksheets/sheet1.xml': encode('<worksheet/>'),
    };

    expect(sheetPartPaths(archive)).toEqual(['xl/worksheets/sheet1.xml']);
  });
});
