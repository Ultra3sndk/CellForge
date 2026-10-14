/**
 * Reading files another implementation wrote.
 *
 * Every fixture in this repository used to be written by the same library the
 * reader is built on, so the two halves of one lineage agreed with each other —
 * and the defects that mattered were all reading defects. `openpyxl`, a Python
 * implementation that shares no code with this project, writes these files.
 *
 * The expectations are stated here rather than in the generator: the generator
 * says what the file contains, this file says what the model must find in it, and
 * keeping the two apart is what makes the check a check.
 *
 * Skipped when the private Python environment is absent, like the other harnesses.
 */

import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { resolveStyle, type CellStyleModel, type WorkbookModel } from '@cellforge/model';
import { readWorkbook, type CompatibilityReport } from '@cellforge/xlsx-io';
import { beforeAll, describe, expect, it } from 'vitest';

import { roundTrip, silentLosses } from '../../corpus/roundtrip.js';

/** Interpreter of the private environment. */
const pythonPath = fileURLToPath(new URL('../../../.cache/venv/bin/python', import.meta.url));

/** Generator of the foreign fixtures. */
const generatorPath = fileURLToPath(new URL('../make_openpyxl_fixtures.py', import.meta.url));

/** Where the fixtures are written. */
const fixtureDirectory = fileURLToPath(new URL('../../../.cache/verify/foreign/', import.meta.url));

/** Probe for the environment, so an absent one skips rather than fails. */
const probe = existsSync(pythonPath)
  ? spawnSync(pythonPath, ['-c', 'import openpyxl'], { encoding: 'utf8' })
  : undefined;

/** Whether an independent writer can run here. */
const available = probe !== undefined && probe.status === 0;

/**
 * Reads one fixture with the application's own reader.
 *
 * @param name Fixture name, without the prefix or the extension.
 * @returns The model and its report.
 */
async function readFixture(name: string): Promise<{ model: WorkbookModel; report: CompatibilityReport }> {
  const bytes = new Uint8Array(readFileSync(`${fixtureDirectory}openpyxl-${name}.xlsx`));
  return readWorkbook(bytes, { id: `foreign-${name}` });
}

/**
 * Reads the style a cell resolves to.
 *
 * @param model Workbook owning the cell.
 * @param reference A1 reference.
 * @returns The style record.
 */
function styleOf(model: WorkbookModel, reference: string): CellStyleModel {
  return resolveStyle(model, model.sheets[0]!.cells.get(reference)?.s);
}

describe.skipIf(!available)('files written by another implementation', () => {
  beforeAll(() => {
    mkdirSync(fixtureDirectory, { recursive: true });
    const written = spawnSync(pythonPath, [generatorPath, fixtureDirectory], { encoding: 'utf8' });
    if (written.status !== 0) throw new Error(`fixture generation failed:\n${written.stdout}${written.stderr}`);
  });

  describe('values', () => {
    it('reads numbers, text, booleans, and every error', async () => {
      const { model } = await readFixture('values');
      const sheet = model.sheets[0]!;

      expect(sheet.cells.get('A1')?.v).toBe(0);
      expect(sheet.cells.get('A3')?.v).toBe(1250.5);
      expect(sheet.cells.get('A4')?.v).toBe(-0.5);
      expect(sheet.cells.get('A6')?.v).toBe(123456789012);
      expect(sheet.cells.get('B2')?.v).toBe('accentué éàüç');
      expect(sheet.cells.get('B3')?.v).toBe('avec\ttabulation');
      expect(sheet.cells.get('B4')?.v).toBe('avec "guillemets"');
      expect(sheet.cells.get('B6')?.v).toBe('0123');
      expect(sheet.cells.get('C1')?.v).toBe(true);
      expect(sheet.cells.get('C2')?.v).toBe(false);

      const errors = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'];
      errors.forEach((error, index) => {
        const cell = sheet.cells.get(`D${index + 1}`);
        expect(cell?.t, error).toBe('e');
        expect(cell?.v, error).toBe(error);
      });

      // `#GETTING_DATA` is not among the error codes the other implementation
      // recognises, so it stored it as an inline string — the file holds a
      // string, and reading it as one is right. This is what an interoperability
      // check is for: the difference is the writer's, not the reader's.
      expect(sheet.cells.get('D8')).toMatchObject({ t: 's', v: '#GETTING_DATA' });
    });

    it('keeps dates as serials with the format that names them', async () => {
      const { model } = await readFixture('values');
      const sheet = model.sheets[0]!;

      // 60 is the day the format calls 1900-02-29, which does not exist.
      expect(sheet.cells.get('E3')?.v).toBe(60);
      expect(sheet.cells.get('E3')?.t).toBe('n');
      expect(sheet.cells.get('E3')?.z).toBe('yyyy-mm-dd');
      expect(sheet.cells.get('E5')?.v).toBe(45000);
      expect(sheet.cells.get('F5')?.z).toBe('dd/mm/yyyy hh:mm');
    });

    it('reads formulas, including one that refers to another sheet', async () => {
      const { model } = await readFixture('values');
      const sheet = model.sheets[0]!;

      expect(sheet.cells.get('G1')?.f).toBe('SUM(A1:A3)');
      expect(sheet.cells.get('G2')?.f).toBe('IF(A1>0,"positif","négatif")');
      expect(sheet.cells.get('H1')?.f).toBe('Second!A1');
      expect(model.sheets[1]?.name).toBe('Second');
    });

    it('reports no loss for a file that holds only what the model carries', async () => {
      const { report } = await readFixture('values');

      expect(report.dropped).toEqual([]);
      expect(report.degraded).toEqual([]);
    });
  });

  describe('styles', () => {
    it('reads every border line style, with its colours', async () => {
      const { model } = await readFixture('styles');
      const styles = ['thin', 'medium', 'dashed', 'dotted', 'double', 'thick', 'hair', 'mediumDashed'];

      styles.forEach((style, index) => {
        const border = styleOf(model, `A${index + 1}`).border;
        expect(border?.top?.style, style).toBe(style);
        expect(border?.top?.color, style).toBe('FFFF0000');
        expect(border?.bottom?.color, style).toBe('FF0000FF');
      });
    });

    it('reads a diagonal edge and both of its directions', async () => {
      const { model } = await readFixture('styles');

      expect(styleOf(model, 'A9').border).toMatchObject({
        diagonal: { style: 'thin', color: 'FF00FF00' },
        diagonalUp: true,
        diagonalDown: true,
      });
      expect(styleOf(model, 'A10').border).toMatchObject({ diagonalDown: true });
      expect(styleOf(model, 'C4').border).toMatchObject({ diagonalDown: true });
    });

    it('reads pattern fills with both of their colours', async () => {
      const { model } = await readFixture('styles');

      expect(styleOf(model, 'A11').fill).toMatchObject({ pattern: 'solid', fgColor: 'FFFFFF00' });
      expect(styleOf(model, 'A12').fill).toMatchObject({
        pattern: 'darkGray',
        fgColor: 'FF808080',
        bgColor: 'FFFFFFFF',
      });
      expect(styleOf(model, 'A13').fill).toMatchObject({
        pattern: 'lightUp',
        fgColor: 'FF00FF00',
        bgColor: 'FF0000FF',
      });
      expect(styleOf(model, 'C3').fill).toMatchObject({ pattern: 'solid', fgColor: 'FF00B0F0' });
    });

    it('reads font decorations', async () => {
      const { model } = await readFixture('styles');

      expect(styleOf(model, 'A14').font).toMatchObject({ name: 'Arial', size: 14, bold: true });
      expect(styleOf(model, 'A15').font).toMatchObject({ italic: true });
      expect(styleOf(model, 'A16').font).toMatchObject({ underline: true });
      expect(styleOf(model, 'A18').font).toMatchObject({ strike: true });
      expect(styleOf(model, 'A19').font).toMatchObject({ color: 'FFFF0000' });
      expect(styleOf(model, 'A20').font).toMatchObject({
        bold: true,
        italic: true,
        underline: true,
        strike: true,
        color: 'FF00B0F0',
      });
    });

    it('reads the alignment attributes the library drops', async () => {
      const { model } = await readFixture('styles');

      expect(styleOf(model, 'A23').alignment).toMatchObject({ horizontal: 'left' });
      expect(styleOf(model, 'A26').alignment).toMatchObject({ horizontal: 'fill', vertical: 'bottom' });
      expect(styleOf(model, 'A27').alignment).toMatchObject({ horizontal: 'justify', vertical: 'justify' });
      expect(styleOf(model, 'A28').alignment).toMatchObject({
        horizontal: 'centerContinuous',
        vertical: 'distributed',
      });
      expect(styleOf(model, 'A29').alignment).toMatchObject({ horizontal: 'distributed' });
      expect(styleOf(model, 'A31').alignment).toMatchObject({ textRotation: 45 });
      expect(styleOf(model, 'A32').alignment).toMatchObject({ textRotation: 255 });
      expect(styleOf(model, 'A33').alignment).toMatchObject({ indent: 3 });
      expect(styleOf(model, 'A34').alignment).toMatchObject({ shrinkToFit: true });
      expect(styleOf(model, 'A35').alignment).toMatchObject({ readingOrder: 2 });
      expect(styleOf(model, 'A36').alignment).toMatchObject({ wrapText: true, horizontal: 'center' });
    });

    it('reads custom number formats', async () => {
      const { model } = await readFixture('styles');

      expect(styleOf(model, 'A37').numFmt ?? model.sheets[0]!.cells.get('A37')?.z).toBe('#,##0.00');
      expect(styleOf(model, 'A38').numFmt ?? model.sheets[0]!.cells.get('A38')?.z).toBe('0.00%');
      expect(styleOf(model, 'A41').numFmt ?? model.sheets[0]!.cells.get('A41')?.z).toBe('0.0');
    });

    it('carries the double underline and the super- and subscript instead of reporting them', async () => {
      const { model, report } = await readFixture('styles');
      const features = [...report.degraded, ...report.dropped].map((finding) => finding.feature);

      expect(styleOf(model, 'A17').font).toMatchObject({ underline: true, underlineStyle: 'double' });
      expect(styleOf(model, 'A16').font?.underlineStyle).toBeUndefined();
      expect(styleOf(model, 'A21').font).toMatchObject({ vertAlign: 'superscript' });
      expect(styleOf(model, 'A22').font).toMatchObject({ vertAlign: 'subscript' });
      expect(features).not.toContain('fontAttributes');
    });
  });

  describe('structure', () => {
    it('reads the worksheet layout', async () => {
      const { model } = await readFixture('structure');
      const sheet = model.sheets[0]!;

      expect(sheet.merges).toHaveLength(2);
      expect(sheet.panes).toEqual({ frozenRows: 1, frozenCols: 2 });
      expect(sheet.colWidths.get(1)).toBe(25.5);
      expect(sheet.rowHeights.get(0)).toBe(30);
      expect(sheet.rowHeights.get(9)).toBe(45);
      expect(sheet.hiddenCols.has(5)).toBe(true);
      expect(sheet.hiddenRows.has(11)).toBe(true);
      expect(sheet.autoFilter).toEqual({ start: { row: 0, col: 0 }, end: { row: 11, col: 3 } });
      expect(sheet.tabColor?.toUpperCase()).toContain('00B0F0');
    });

    it('reads the view settings a foreign writer stated', async () => {
      const { model } = await readFixture('structure');
      const sheet = model.sheets[0]!;

      expect(sheet.showGridLines).toBe(false);
      expect(sheet.zoomScale).toBe(150);
      expect(sheet.rightToLeft).toBe(true);
    });

    it('reads the rest of what a foreign writer said about the view and the layout', async () => {
      const { model } = await readFixture('structure');
      const sheet = model.sheets[0]!;

      expect(sheet.showZeros).toBe(false);
      expect(sheet.showFormulas).toBe(true);
      expect(sheet.showRowColHeaders).toBe(false);
      expect(sheet.viewMode).toBe('pageLayout');
      expect(sheet.zoomScaleNormal).toBe(120);
      expect(sheet.baseColWidth).toBe(10);
      expect(sheet.customHeight).toBe(true);
      expect(sheet.thickTop).toBe(true);
      expect(sheet.thickBottom).toBe(true);
    });

    it('keeps the view attributes it has no name for', async () => {
      // The only direction that can prove this: a file this project never wrote,
      // holding attribute names no field of the model mentions.
      const { model } = await readFixture('structure');
      const sheet = model.sheets[0]!;

      expect([...(sheet.preservedViewAttributes ?? [])].sort()).toEqual([
        ['showRuler', '0'],
        ['topLeftCell', 'B4'],
      ]);
    });

    it('reads where a foreign writer left the cursor', async () => {
      const { model } = await readFixture('structure');

      expect(model.sheets[0]!.selections).toEqual([
        { pane: 'bottomRight', activeCell: 'C7', sqref: 'C7 D9:E11' },
      ]);
    });

    it('reads a cursor a foreign writer placed on the first cell too', async () => {
      // openpyxl states `A1` on every sheet it writes, without being asked. That
      // is a statement like any other — it is simply the least interesting one —
      // and reading it is what makes the check above meaningful rather than a
      // coincidence of what the fixture happened to hold.
      const { model } = await readFixture('structure');

      expect(model.sheets[1]!.selections).toEqual([{ activeCell: 'A1', sqref: 'A1' }]);
    });

    it('reads a split view a foreign writer stated', async () => {
      // The one attribute that tells a split from a frozen pane: read as frozen,
      // the sheet would move its rows instead of dividing them.
      const { model } = await readFixture('structure');
      const split = model.sheets.find((sheet) => sheet.name === 'Fractionnée')!;

      expect(split.splitPanes).toEqual({ x: 2000, y: 1200, topLeftCell: 'C4', activePane: 'bottomRight' });
      expect(split.panes).toEqual({ frozenRows: 0, frozenCols: 0 });
    });

    it('does not mistake a pane for a view setting', async () => {
      // The pane lives inside the same element. Reading its attributes as view
      // settings wrote `state="frozen"` onto `<sheetView>`, which no reader
      // should have to make sense of.
      const { model } = await readFixture('structure');
      const names = [...(model.sheets[0]!.preservedViewAttributes?.keys() ?? [])];

      expect(names).not.toContain('state');
      expect(names).not.toContain('activePane');
      expect(names).not.toContain('ySplit');
    });

    it('says nothing about a view a foreign writer left unsaid', async () => {
      // The other sheets never mention the grid: a reader that filled in a
      // default would make every save an edit of something nobody changed.
      const { model } = await readFixture('structure');

      expect(model.sheets[1]!.showGridLines).toBeUndefined();
      expect(model.sheets[1]!.zoomScale).toBeUndefined();
      expect(model.sheets[1]!.rightToLeft).toBeUndefined();
      expect(model.sheets[1]!.showZeros).toBeUndefined();
      expect(model.sheets[1]!.viewMode).toBeUndefined();
      expect(model.sheets[1]!.zeroHeight).toBeUndefined();
      expect(model.sheets[1]!.thickTop).toBeUndefined();
      expect(model.sheets[1]!.preservedViewAttributes).toBeUndefined();
    });

    it('reads the grouping of rows and of columns', async () => {
      const { model } = await readFixture('structure');
      const sheet = model.sheets[0]!;

      expect([...sheet.rowLevels]).toEqual([
        [4, 1],
        [5, 1],
        [6, 2],
      ]);
      expect([...sheet.colLevels]).toEqual([
        [1, 1],
        [2, 1],
      ]);
    });

    it('reads the visibility of every worksheet and the tab that was open', async () => {
      const { model } = await readFixture('structure');

      expect(model.sheets.map((sheet) => [sheet.name, sheet.visibility])).toEqual([
        ['Structure', 'visible'],
        ['Masquée', 'hidden'],
        ['Très masquée', 'veryHidden'],
        ['Nom avec espaces', 'visible'],
        ['Fractionnée', 'visible'],
      ]);
      expect(model.activeSheet).toBe(3);
    });

    it('reads defined names, including one scoped to a worksheet', async () => {
      const { model } = await readFixture('structure');
      const byName = new Map(model.definedNames.map((name) => [name.name, name]));

      expect(byName.get('Zone')?.refersTo).toBe('Structure!$A$1:$A$3');
      expect(byName.get('Zone')?.sheetId).toBeUndefined();
      expect(byName.get('Locale')?.sheetId).toBe(model.sheets[0]!.id);
      expect(byName.get('Caché')?.hidden).toBe(true);
    });

    it('keeps the elements and the parts it does not interpret', async () => {
      const { model } = await readFixture('structure');
      const sheet = model.sheets[0]!;

      // Three features the model carries verbatim, plus the comment's drawing.
      expect([...sheet.preservedElements.keys()]).toContain('sheetProtection');
      expect([...sheet.preservedElements.keys()]).toContain('conditionalFormatting');
      expect([...sheet.preservedElements.keys()]).toContain('dataValidations');
      expect([...sheet.preservedElements.keys()]).toContain('legacyDrawing');
      expect(sheet.preservedElements.get('dataValidations')?.join('')).toContain('"oui,non"');
      expect([...model.preservedParts.keys()]).toContain('xl/comments/comment1.xml');
      expect([...model.preservedParts.keys()]).toContain('xl/drawings/commentsDrawing1.vml');
    });
  });
});

describe.skipIf(!available)('a file written elsewhere, saved by this application', () => {
  // The most common thing a user does: open a workbook Excel produced, edit it,
  // save it. Everything else in this repository checks one half of that — a
  // foreign reader on our output, or our reader on a foreign file — and none of
  // them check that the file survives the save in between.
  const names = ['values', 'styles', 'structure'];

  for (const name of names) {
    it(`${name} survives three round trips of our own writing`, async () => {
      const bytes = new Uint8Array(readFileSync(`${fixtureDirectory}openpyxl-${name}.xlsx`));
      const outcome = await roundTrip(bytes);
      const silent = silentLosses(outcome);

      if (silent.length > 0) {
        throw new Error(
          [
            `${name}: ${silent.length} loss(es) nothing warned about, warnings: ${outcome.predicted.join(', ') || 'none'}`,
            ...silent.map((difference) => `  - ${difference.where}: ${difference.detail}`),
          ].join('\n'),
        );
      }
    });
  }

  it('keeps what the foreign file said about values, dates, and errors', async () => {
    const bytes = new Uint8Array(readFileSync(`${fixtureDirectory}openpyxl-values.xlsx`));
    const last = (await roundTrip(bytes)).models.at(-1)!;
    const sheet = last.sheets[0]!;

    expect(sheet.cells.get('A3')?.v).toBe(1250.5);
    expect(sheet.cells.get('E3')?.v).toBe(60);
    expect(sheet.cells.get('E3')?.z).toBe('yyyy-mm-dd');
    expect(sheet.cells.get('D2')?.t).toBe('e');
    expect(sheet.cells.get('D2')?.v).toBe('#DIV/0!');
    expect(sheet.cells.get('G1')?.f).toBe('SUM(A1:A3)');
  });

  it('keeps what the foreign file said about the workbook structure', async () => {
    const bytes = new Uint8Array(readFileSync(`${fixtureDirectory}openpyxl-structure.xlsx`));
    const last = (await roundTrip(bytes)).models.at(-1)!;
    const sheet = last.sheets[0]!;

    expect(last.sheets.map((entry) => entry.visibility)).toEqual([
      'visible',
      'hidden',
      'veryHidden',
      'visible',
      'visible',
    ]);
    expect(last.activeSheet).toBe(3);
    expect(sheet.merges).toHaveLength(2);
    expect(sheet.panes).toEqual({ frozenRows: 1, frozenCols: 2 });
    expect(sheet.hiddenCols.has(5)).toBe(true);
    expect(sheet.hiddenRows.has(11)).toBe(true);
    expect(sheet.autoFilter).toEqual({ start: { row: 0, col: 0 }, end: { row: 11, col: 3 } });
    expect(sheet.tabColor?.toUpperCase()).toContain('00B0F0');
    expect(sheet.rowLevels.get(6)).toBe(2);
    expect(last.definedNames.some((entry) => entry.name === 'Locale' && entry.sheetId === last.sheets[0]!.id)).toBe(
      true,
    );
  });

  it('keeps the features it carries verbatim through the save', async () => {
    const bytes = new Uint8Array(readFileSync(`${fixtureDirectory}openpyxl-structure.xlsx`));
    const last = (await roundTrip(bytes)).models.at(-1)!;
    const sheet = last.sheets[0]!;

    expect([...sheet.preservedElements.keys()]).toContain('dataValidations');
    expect([...sheet.preservedElements.keys()]).toContain('conditionalFormatting');
    expect([...sheet.preservedElements.keys()]).toContain('sheetProtection');
    expect([...last.preservedParts.keys()]).toContain('xl/comments/comment1.xml');
  });
});

describe.skipIf(!available)('what another writer states that this application now carries', () => {
  // These were reported as reduced until the model learned gradients, theme
  // colours and double underlines. The file is still the independent proof:
  // openpyxl wrote it, not this project.
  it('carries a gradient fill, a theme colour and a double underline without reporting them', async () => {
    const { model, report } = await readFixture('degraded');
    const features = [...report.degraded, ...report.dropped].map((finding) => finding.feature);

    expect(features).not.toContain('gradientFills');
    expect(features).not.toContain('fontAttributes');
    expect(features).not.toContain('themeColors');

    const fill = styleOf(model, 'A1').fill;
    expect(fill?.gradient?.stops.map((stop) => stop.color)).toEqual(['FFFF0000', 'FF0000FF']);
    expect(fill?.fgColor).toBe('FFFF0000');
    // openpyxl writes the Office 2007 theme, whose accent 1 is 4F81BD: the colour is
    // resolved against the palette the file carries, not against ours.
    expect(styleOf(model, 'A2').font).toMatchObject({ colorTheme: { theme: 4 }, color: 'FF4F81BD' });
    expect(model.themePalette?.[4]).toBe('FF4F81BD');
    expect(styleOf(model, 'A3').font).toMatchObject({ underline: true, underlineStyle: 'double' });
  });

  it('keeps the values of the file', async () => {
    const { model } = await readFixture('degraded');
    const sheet = model.sheets[0]!;

    expect(sheet.cells.get('A1')?.v).toBe('dégradé');
    expect(sheet.cells.get('A2')?.v).toBe('couleur de thème');
    expect(sheet.cells.get('A3')?.v).toBe('souligné double');
  });
});
