/**
 * Random reference workbooks.
 *
 * The matrix covers one axis at a time; every defect this project actually found
 * lived in a *combination* of axes. This draws workbooks from seeds, so it
 * explores combinations nobody wrote down — and it prints the seed, so a failure
 * is reproducible rather than merely reported.
 *
 * Everything generated is a feature the project claims to preserve, so an
 * unexplained difference is a defect. A warning is a failure too: a workbook that
 * starts warning hides a silent loss behind an announced one.
 */

import { readWorkbook, writeWorkbook } from '@cellforge/xlsx-io';
import { describe, expect, it } from 'vitest';

import { compareWorkbooks } from '../compare.js';
import { randomWorkbook } from '../fuzz.js';
import { roundTrip, silentLosses } from '../roundtrip.js';

/**
 * How many workbooks to draw.
 *
 * A trade-off: forty already produce some fifteen hundred cells, seventy
 * worksheets, and hundreds of styles between them, and the whole draw costs
 * about a second. Doubling it costs another second and explores combinations
 * nobody wrote down, which is the point.
 */
const SEEDS = 80;

describe('random reference workbooks', () => {
  it(`${SEEDS} seeds survive three round trips without loss or warning`, async () => {
    const failures: string[] = [];

    for (let seed = 1; seed <= SEEDS; seed += 1) {
      const outcome = await roundTrip(await writeWorkbook(randomWorkbook(seed)));
      const silent = silentLosses(outcome);
      if (silent.length === 0 && outcome.predicted.length === 0) continue;

      failures.push(
        [
          `seed ${seed}: ${silent.length} silent difference(s), warned about: ${outcome.predicted.join(', ') || 'nothing'}`,
          ...silent.slice(0, 6).map((difference) => `    - ${difference.where}: ${difference.detail}`),
        ].join('\n'),
      );
    }

    expect(failures.join('\n')).toBe('');
  });

  it('gives back everything a drawn workbook states', async () => {
    // The round trips above start from a file, so they cannot see a property the
    // *writer* fails to state: by the time anything is read, it is already gone.
    // Comparing the drawn model with the one that comes back closes that blind
    // spot for combinations nobody wrote down — which is where the defects this
    // project has found actually lived. Styles are compared with the format's own
    // defaults normalised, and the only difference left excused is a hyperlink
    // that comes back as a field *as well* as the raw element: a gain, not a loss.
    const failures: string[] = [];

    for (let seed = 1; seed <= SEEDS; seed += 1) {
      const workbook = randomWorkbook(seed);
      const back = (await readWorkbook(await writeWorkbook(workbook))).model;
      const rest = compareWorkbooks(workbook, back).filter(
        (difference) => !difference.detail.startsWith('hyperlink '),
      );
      if (rest.length === 0) continue;
      failures.push(
        [
          `seed ${seed}: ${rest.length} difference(s) the file could have carried`,
          ...rest.slice(0, 6).map((difference) => `    - ${difference.where}: ${difference.detail}`),
        ].join('\n'),
      );
    }

    expect(failures.join('\n')).toBe('');
  });

  it('draws the same workbook from the same seed', () => {
    const first = randomWorkbook(7);
    const second = randomWorkbook(7);
    // What is compared is what the seed draws. Identifiers are not part of it:
    // they are random by construction, so comparing them would fail for a reason
    // that has nothing to do with the drawing — which is exactly what happened the
    // day a seed started drawing a name scoped to a sheet. The scope itself is
    // drawn, so it is compared, as the position of the sheet it names.
    const describeWorkbook = (workbook: ReturnType<typeof randomWorkbook>): string =>
      JSON.stringify([
        workbook.sheets.map((sheet) => [
          sheet.name,
          sheet.visibility,
          [...sheet.cells].map(([key, cell]) => [key, cell.t, cell.v ?? null, cell.s ?? null]).sort(),
          [...sheet.rowLevels].sort(),
          [...sheet.colWidths].sort(),
          sheet.defaultColWidth,
          sheet.tabColor ?? null,
          sheet.showGridLines ?? null,
          sheet.zoomScale ?? null,
          sheet.rightToLeft ?? null,
        ]),
        workbook.activeSheet,
        workbook.definedNames.map((name) => ({
          name: name.name,
          refersTo: name.refersTo,
          sheet: name.sheetId === undefined ? null : workbook.sheets.findIndex((sheet) => sheet.id === name.sheetId),
          hidden: name.hidden ?? false,
        })),
      ]);

    expect(describeWorkbook(second)).toBe(describeWorkbook(first));
    expect(describeWorkbook(randomWorkbook(8))).not.toBe(describeWorkbook(first));
  });
});
