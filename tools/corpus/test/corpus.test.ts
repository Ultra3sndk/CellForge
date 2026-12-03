/**
 * The corpus harness.
 *
 * Two layers are tested here. The first is synthetic: a workbook exercising
 * everything this application claims to preserve must survive three round trips
 * without a single difference, which is what makes the harness worth pointing at
 * a real file. The second is the corpus itself: whatever `fixtures/private/`
 * holds is run through the same mill, and the suite skips while that directory
 * is absent — `pnpm test` has to stay runnable on a machine that has no corpus.
 *
 * What a model comparison cannot see is stated plainly rather than papered over:
 * a double underline that comes back single produces no difference in the model,
 * because the model never held the variant. That loss is the compatibility
 * report's business, which is why the report is checked here too.
 */

import { readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import {
  addSheet,
  applyStyleToRange,
  createEmptyWorkbook,
  parseRange,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

import { roundTrip, silentLosses, type RoundTripOutcome } from '../roundtrip.js';

/** Directory the private corpus lives in; absent until a user creates it. */
const corpusDirectory = fileURLToPath(new URL('../../../fixtures/private/', import.meta.url));

/**
 * Lists the corpus workbooks, if any.
 *
 * @returns Relative paths, sorted.
 */
function corpusFiles(): string[] {
  try {
    return readdirSync(corpusDirectory, { recursive: true, encoding: 'utf8' })
      .filter((name) => name.toLowerCase().endsWith('.xlsx'))
      .sort();
  } catch {
    return [];
  }
}

const corpus = corpusFiles();

/**
 * Builds a workbook exercising everything the report calls preserved.
 *
 * @returns A workbook that must survive a round trip untouched.
 */
function richWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'titre');
  setCellValue(sheet, 'A2', 1250.5);
  setCellValue(sheet, 'B2', true);
  setCellValue(sheet, 'C2', 'texte accentué');
  setCellValue(sheet, 'D2', 45_000);
  sheet.cells.get('D2')!.z = 'yyyy-mm-dd';

  applyStyleToRange(workbook, sheet, parseRange('A1')!, {
    font: { name: 'Arial', size: 12, bold: true, italic: true, underline: true, strike: true, color: 'FFFF0000' },
    fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' },
    border: {
      top: { style: 'dashed', color: 'FF00FF00' },
      right: { style: 'dotted' },
      bottom: { style: 'double' },
      left: { style: 'thick' },
      diagonal: { style: 'thin' },
      diagonalUp: true,
    },
    alignment: { horizontal: 'justify', vertical: 'distributed', textRotation: 45, indent: 2, shrinkToFit: true },
  });

  sheet.merges.push(parseRange('C1:D1')!);
  sheet.panes = { frozenRows: 1, frozenCols: 1 };
  sheet.colWidths.set(2, 14);
  sheet.rowHeights.set(4, 22);
  sheet.hiddenRows.add(6);
  sheet.hiddenCols.add(7);
  sheet.rowLevels.set(2, 1);
  sheet.rowLevels.set(3, 2);
  sheet.colLevels.set(1, 1);
  sheet.tabColor = 'FF00B0F0';
  sheet.autoFilter = parseRange('A1:C9')!;
  sheet.preservedElements.set('sheetProtection', ['<sheetProtection sheet="1"/>']);
  sheet.preservedElements.set('dataValidations', [
    '<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>"oui,non"</formula1></dataValidation></dataValidations>',
  ]);

  const second = addSheet(workbook, 'Seconde');
  setCellValue(second, 'A1', 1);
  setCellValue(second, 'A2', 2);

  workbook.definedNames.push({ name: 'Zone', refersTo: 'Feuille!$A$1:$B$2' });
  workbook.props = { title: 'Essai', creator: 'CellForge' };
  workbook.preservedParts.set('xl/charts/chart1.xml', new Uint8Array([1, 2, 3, 4]));
  workbook.preservedContentTypes = '<Types/>';
  return workbook;
}

/**
 * Builds an outcome by hand, to test the policy rather than a file.
 *
 * @param detail Difference to judge.
 * @param predicted Features the reports flagged.
 * @param where Location label, `Feuille!A1` by default.
 * @returns An outcome holding exactly that.
 */
function outcomeWith(detail: string, predicted: string[], where = 'Feuille!A1'): RoundTripOutcome {
  const difference = { where, detail };
  return {
    differences: [difference],
    perRound: [[difference]],
    predicted,
    report: { preserved: [], degraded: [], dropped: [], parts: [] },
    models: [],
  };
}

describe('a workbook this application wrote', () => {
  it('survives three round trips without a single difference', async () => {
    const outcome = await roundTrip(await writeWorkbook(richWorkbook()));

    expect(outcome.differences).toEqual([]);
    expect(outcome.perRound.flat()).toEqual([]);
    expect(outcome.predicted).toEqual([]);
  });

  it('keeps every cell value, type, and formula', async () => {
    const outcome = await roundTrip(await writeWorkbook(richWorkbook()));
    const before = outcome.models[0]!;
    const after = outcome.models[outcome.models.length - 1]!;

    for (const sheet of before.sheets) {
      const same = after.sheets.find((candidate) => candidate.name === sheet.name)!;
      for (const [key, cell] of sheet.cells) {
        expect(same.cells.get(key)?.v).toEqual(cell.v);
        expect(same.cells.get(key)?.t).toEqual(cell.t);
      }
    }
  });
});

describe('judging a difference', () => {
  it('reports a style difference once a warning describes it', () => {
    expect(silentLosses(outcomeWith('style [null] became [null,null]', ['gradientFills']))).toEqual([]);
  });

  it('does not let an unrelated warning excuse a style difference', () => {
    expect(silentLosses(outcomeWith('style [null] became [null,null]', ['macros']))).toHaveLength(1);
    // A fill warning must not excuse a lost font or border on a full 5-slot style tuple.
    expect(
      silentLosses(
        outcomeWith(
          'style [[null,null,true,null,null,null,null,null,null,null],null,null,null,null] became [null,null,null,null,null]',
          ['gradientFills'],
        ),
      ),
    ).toHaveLength(1);
    // A fill warning does excuse a fill slot difference.
    expect(
      silentLosses(
        outcomeWith(
          'style [null,["solid","FFFF0000",null,null,null,null],null,null,null] became [null,null,null,null,null]',
          ['gradientFills'],
        ),
      ),
    ).toEqual([]);
  });

  it('never lets a warning excuse a value, a formula, or a merge', () => {
    for (const detail of ['value 1 became 2', 'formula "A1" became absent', '1 sheets became 0']) {
      expect(silentLosses(outcomeWith(detail, ['gradientFills', 'macros']))).toHaveLength(1);
    }
  });

  it('excuses a dropped part only when its own warning names it', () => {
    const relationship = (detail: string, predicted: string[]): RoundTripOutcome =>
      outcomeWith(detail, predicted, 'workbook (preservedWorkbookRelationships)');
    const carried = (detail: string, predicted: string[]): RoundTripOutcome =>
      outcomeWith(detail, predicted, 'workbook (preservedParts)');
    const chain = 'relationship to xl/calcChain.xml came back absent';

    // The shape the corpus harness met on its first real file: the reader keeps
    // the relationship that names the calculation chain, and the writer drops the
    // part and its relationship together. Announced, it is not a silent loss.
    expect(silentLosses(relationship(chain, ['calcChain']))).toEqual([]);
    expect(silentLosses(carried('xl/calcChain.xml (1204 bytes) became absent', ['calcChain']))).toEqual([]);

    // Without the warning, the same difference is a loss — which is what makes
    // the warning worth having.
    expect(silentLosses(relationship(chain, []))).toHaveLength(1);

    // And a warning about a different part does not cover it. This is the rule
    // that used to be flat: any missing part was excused as soon as macros were
    // mentioned, so a lost chart could hide behind a macro warning.
    expect(silentLosses(relationship(chain, ['macros']))).toHaveLength(1);
    expect(silentLosses(carried('xl/charts/chart1.xml (1204 bytes) became absent', ['macros']))).toHaveLength(1);
    expect(silentLosses(carried('xl/vbaProject.bin (2048 bytes) became absent', ['macros']))).toEqual([]);
  });
});

describe.skipIf(corpus.length === 0)('the private corpus', () => {
  for (const relative of corpus) {
    it(`${relative} survives three round trips without silent loss`, async () => {
      const bytes = new Uint8Array(readFileSync(`${corpusDirectory}${relative}`));
      const outcome = await roundTrip(bytes);

      if (silentLosses(outcome).length > 0) {
        // The failure message is the measurement: which cell or which structure
        // changed without the report saying it would.
        throw new Error(
          `${relative}: losses nothing warned about\n` +
            silentLosses(outcome)
              .map((difference) => `  - ${difference.where}: ${difference.detail}`)
              .join('\n'),
        );
      }

      // A warned-about loss is allowed, but it is printed, because a corpus run
      // that says nothing about what it lost would be a corpus run nobody reads.
      if (outcome.differences.length > 0) {
        console.log(
          `${relative}: ${outcome.differences.length} difference(s), all covered by: ${outcome.predicted.join(', ')}`,
        );
      }
      expect(outcome.differences.length === 0 || outcome.predicted.length > 0).toBe(true);
    });
  }
});
