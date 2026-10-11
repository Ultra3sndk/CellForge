/**
 * The reference matrix.
 *
 * Eight workbooks, one per axis of the N1 matrix, each of which must survive three
 * round trips without a difference **and** without a warning. The second half
 * matters as much as the first: a workbook that starts warning about a loss hides
 * any silent loss behind an announced one, and a warning that fires on a file
 * that lost nothing is a warning users learn to ignore.
 *
 * These are generated rather than committed as binaries, so that a disagreement
 * about what the fixture contains is settled in review rather than by unzipping.
 */

import { writeWorkbook } from '@cellforge/xlsx-io';
import { readWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

import { compareWorkbooks, type Difference } from '../compare.js';
import { referenceWorkbooks } from '../matrix.js';
import { roundTrip, silentLosses } from '../roundtrip.js';

/**
 * Differences a model built by hand and a model read from a file may legitimately
 * disagree about.
 *
 * Each entry is a design decision rather than a defect, and naming them all in
 * one place is what stops a new excuse from being added quietly:
 *
 * - **a style**: the format has a default record, so a cell with no style reads
 *   back with one, and a number format the model holds on the *style* is written
 *   on the *cell*;
 * - **a number format that appears** where the model stated none, for the same
 *   reason — nothing is lost when a format appears;
 * - **the `General` format**: the format calls it the absence of a format, and
 *   the reader normalises it to that, which changes nothing on screen;
 * - **a hyperlink**: it is resolved on read from the hyperlinks element, which
 *   the file kept verbatim;
 * - **the parts and elements carried verbatim**: what is read back is the file's
 *   own, so a model built by hand has fewer of them;
 * - **the document properties**: they travel in the file's own
 *   `docProps/core.xml`, which is copied rather than rewritten from the model.
 *
 * @param difference Difference to judge.
 * @returns `true` when it is one of those known asymmetries.
 */
function isStructuralAsymmetry(difference: Difference): boolean {
  // One entry, and it is a gain rather than a loss: a hyperlink a model states as
  // raw XML comes back as a hyperlink *and* the element, because reading a file
  // promotes it to the model. Nothing is missing, so nothing is reported.
  //
  // Everything else used to be listed here — every style difference, the document
  // properties, the carried parts, the elements kept verbatim — and that list was
  // the harness's blind spot: a writer that dropped a style, a property, or a part
  // was excused in advance. Comparing styles with the format's own defaults
  // normalised (see `compare.ts`) and comparing carried parts losses-only removed
  // the need for the rest, and the comparison now names what it used to hide.
  return difference.detail.startsWith('hyperlink ');
}

describe('the reference matrix', () => {
  for (const { name, workbook } of referenceWorkbooks()) {
    it(`${name} survives three round trips without loss or warning`, async () => {
      const bytes = await writeWorkbook(workbook);
      const outcome = await roundTrip(bytes);

      const silent = silentLosses(outcome);
      if (silent.length > 0 || outcome.predicted.length > 0) {
        throw new Error(
          [
            `${name}: ${silent.length} silent difference(s), warned about: ${outcome.predicted.join(', ') || 'nothing'}`,
            ...silent.map((difference) => `  - ${difference.where}: ${difference.detail}`),
          ].join('\n'),
        );
      }

      expect(outcome.differences).toEqual([]);
    });
  }

  it('gives back everything a file can express', async () => {
    // The round trips above start from a file, so they cannot see a property the
    // *writer* fails to state: by the time anything is read, it is already gone.
    // Comparing the model that was built with the one that comes back closes
    // that blind spot — it is what found the default dimensions, the active
    // sheet, and the visibility of a hidden worksheet, all lost in silence.
    for (const { name, workbook } of referenceWorkbooks()) {
      const back = (await readWorkbook(await writeWorkbook(workbook))).model;
      const rest = compareWorkbooks(workbook, back).filter((difference) => !isStructuralAsymmetry(difference));
      if (rest.length > 0) {
        throw new Error(
          [`${name}: ${rest.length} difference(s) the file could have carried`, ...rest.map((difference) => `  - ${difference.where}: ${difference.detail}`)].join(
            '\n',
          ),
        );
      }
    }
  });

  it('keeps every workbook readable by its own reader after the trips', async () => {
    for (const { name, workbook } of referenceWorkbooks()) {
      const outcome = await roundTrip(await writeWorkbook(workbook));
      const last = outcome.models[outcome.models.length - 1]!;
      expect(last.sheets.length, name).toBe(workbook.sheets.length);
      expect(last.sheets.map((sheet) => sheet.name), name).toEqual(workbook.sheets.map((sheet) => sheet.name));
    }
  });

  it('covers every cell type, error value, and date epoch the model names', async () => {
    const matrix = referenceWorkbooks();
    const values = matrix.find((entry) => entry.name === 'valeurs')!.workbook;
    const types = new Set<string>();
    const errors = new Set<string>();
    for (const sheet of values.sheets) {
      for (const cell of sheet.cells.values()) {
        types.add(cell.t);
        if (cell.t === 'e') errors.add(String(cell.v));
      }
    }

    expect([...types].sort()).toEqual(['b', 'e', 'n', 's']);
    expect(errors.size).toBeGreaterThanOrEqual(14);
    expect(matrix.find((entry) => entry.name === 'dates-1904')!.workbook.dateSystem).toBe('1904');
  });
});
