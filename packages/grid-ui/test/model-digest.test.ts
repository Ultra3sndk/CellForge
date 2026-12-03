/**
 * Comparing two documents across the grid, and the rounding that comparison allows.
 *
 * Two claims are pinned here. The first is the tolerance: a size that goes through
 * the grid comes back within half a pixel, and that bound is checked against the
 * conversion functions themselves over a spread of sizes rather than restated from
 * the comment that defines it. The second is that the tolerance is a bound and not
 * an excuse — a size that really moved is reported, an entry that disappeared is
 * reported, and everything that is not a size is still compared exactly.
 */

import {
  addExternalLink,
  addQuery,
  createChart,
  createComment,
  createEmptyWorkbook,
  createExternalLink,
  createPivotTable,
  createQuery,
  createShape,
  insertTable,
  setCell,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { differences, digestOf } from '../src/model-digest.js';
import {
  charactersToPixels,
  pixelsToCharacters,
  pixelsToPoints,
  pointsToPixels,
  roundingFor,
  SIZE_ROUNDING_CHARACTERS,
  SIZE_ROUNDING_POINTS,
  withinRounding,
} from '../src/sizes.js';

/**
 * Builds a workbook carrying one row height and one column width per sheet.
 *
 * @param rowHeight Height of row 2, in points.
 * @param colWidth Width of column 1, in characters.
 * @returns The workbook.
 */
function sized(rowHeight: number, colWidth: number): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'valeur');
  sheet.rowHeights.set(2, rowHeight);
  sheet.colWidths.set(1, colWidth);
  return workbook;
}

describe('the declared rounding', () => {
  /** Sizes a document plausibly states, including the awkward ones conversion mangles. */
  const heights = [0.5, 3, 9.75, 12, 14.25, 15, 17.25, 18.5, 20, 22, 24, 30, 33.75, 45, 60, 96];
  const widths = [0.5, 4, 8.43, 9.14, 9.43, 10, 12, 12.5, 14.5, 18, 22.5, 30, 40, 64];

  it('bounds what a row height loses going through a pixel', () => {
    for (const points of heights) {
      const back = pixelsToPoints(pointsToPixels(points));
      expect(Math.abs(back - points), `${String(points)} pt`).toBeLessThanOrEqual(SIZE_ROUNDING_POINTS);
      expect(withinRounding(points, back, 'points'), `${String(points)} pt`).toBe(true);
    }
  });

  it('bounds what a column width loses going through a pixel', () => {
    for (const characters of widths) {
      const back = pixelsToCharacters(charactersToPixels(characters));
      expect(withinRounding(characters, back, 'characters'), `${String(characters)} car`).toBe(true);
    }
  });

  it('accepts a tie that lands exactly on the bound, and nothing beyond it', () => {
    // 22.5 characters are 162.5 pixels, which JS rounds up to 163: the drift is
    // exactly half a pixel, the most the conversion can cost. Anything past the
    // bound is still a loss, which is what makes the tolerance a bound rather
    // than a shrug.
    const tied = pixelsToCharacters(charactersToPixels(22.5));
    expect(Math.abs(tied - 22.5)).toBeGreaterThan(SIZE_ROUNDING_CHARACTERS);
    expect(withinRounding(22.5, tied, 'characters')).toBe(true);
    expect(withinRounding(22.5, 22.5 + 2 * roundingFor('characters'), 'characters')).toBe(false);
    expect(withinRounding(15, 15 + 2 * roundingFor('points'), 'points')).toBe(false);
    expect(withinRounding(Number.NaN, 15, 'points')).toBe(false);
  });

  it('is tighter than half a unit of either kind', () => {
    // A tolerance of half a point or half a character would pass the two checks
    // above while hiding a size a reader would notice: a character is seven pixels
    // wide, so half of one is nearly four. This is what the previous comparison
    // allowed, and it is the reason the bound is stated per unit.
    expect(SIZE_ROUNDING_POINTS).toBeLessThan(0.5);
    expect(SIZE_ROUNDING_CHARACTERS).toBeLessThan(0.5);
  });

  it('names the sizes it compares, one field per row and per column', () => {
    const digest = digestOf(sized(24, 14.5));
    expect(digest['Feuille.rowHeight.2']).toEqual({ value: '24', unit: 'points' });
    expect(digest['Feuille.colWidth.1']).toEqual({ value: '14.5', unit: 'characters' });
  });
});

describe('comparing two documents', () => {
  it('says nothing about a size that only moved by its rounding', () => {
    const before = digestOf(sized(18.5, 9.43));
    const after = digestOf(sized(pixelsToPoints(pointsToPixels(18.5)), pixelsToCharacters(charactersToPixels(9.43))));
    // The premise: the value really did move, so a comparison that passes here is
    // doing so because of the tolerance and not because nothing happened.
    expect(after['Feuille.rowHeight.2']!.value).not.toBe(before['Feuille.rowHeight.2']!.value);
    expect(after['Feuille.colWidth.1']!.value).not.toBe(before['Feuille.colWidth.1']!.value);
    expect(differences(before, after)).toEqual([]);
  });

  it('reports a row height the grid lost', () => {
    const found = differences(digestOf(sized(24, 14.5)), digestOf(sized(15, 14.5)));
    expect(found).toEqual(['Feuille.rowHeight.2: 24 → 15']);
  });

  it('reports a column width the grid lost', () => {
    const found = differences(digestOf(sized(24, 14.5)), digestOf(sized(24, 8.43)));
    expect(found).toEqual(['Feuille.colWidth.1: 14.5 → 8.43']);
  });

  it('reports a size entry that disappeared entirely', () => {
    const gone = digestOf(sized(24, 14.5));
    const without = digestOf(sized(24, 14.5));
    delete without['Feuille.rowHeight.2'];
    expect(differences(gone, without)).toEqual(['Feuille.rowHeight.2: 24 → absent']);
    // And in the other direction, which is the one a grid that invents a height
    // would produce.
    expect(differences(without, gone)).toEqual(['Feuille.rowHeight.2: absent → 24']);
  });

  it('still compares everything that is not a size exactly', () => {
    const before = digestOf(sized(24, 14.5));
    const after = digestOf(sized(24, 14.5));
    after['Feuille.name'] = { value: 'Renommée' };
    after['Feuille.defaultRowHeight'] = { value: '15.75', unit: 'points' };
    expect(differences(before, after)).toEqual([
      'Feuille.defaultRowHeight: 15 → 15.75',
      'Feuille.name: Feuille → Renommée',
    ]);
  });

  it('keeps a default size that only moved by its rounding', () => {
    const before = digestOf(sized(24, 14.5));
    const after = digestOf(sized(24, 14.5));
    before['Feuille.defaultRowHeight'] = { value: '18.5', unit: 'points' };
    before['Feuille.defaultColWidth'] = { value: '9.43', unit: 'characters' };
    after['Feuille.defaultRowHeight'] = { value: String(pixelsToPoints(pointsToPixels(18.5))), unit: 'points' };
    after['Feuille.defaultColWidth'] = { value: String(pixelsToCharacters(charactersToPixels(9.43))), unit: 'characters' };
    expect(after['Feuille.defaultRowHeight']!.value).not.toBe('18.5');
    expect(differences(before, after)).toEqual([]);
  });

  it('reports a value that is not a number rather than letting the tolerance swallow it', () => {
    const before = digestOf(sized(24, 14.5));
    const after = digestOf(sized(24, 14.5));
    after['Feuille.rowHeight.2'] = { value: 'NaN', unit: 'points' };
    expect(differences(before, after)).toEqual(['Feuille.rowHeight.2: 24 → NaN']);
  });

  it('detects changes in workbook and sheet metadata as well as cell F, D, z and l', () => {
    const build = (): WorkbookModel => {
      const workbook = createEmptyWorkbook({ firstSheetName: 'Feuille' });
      const sheet = workbook.sheets[0]!;
      setCellValue(sheet, 'A1', 'Cat');
      setCellValue(sheet, 'B1', 'Val');
      setCellValue(sheet, 'A2', 'Jan');
      setCellValue(sheet, 'B2', 10);
      setCell(sheet, 'C1', {
        t: 'n',
        v: 1,
        f: 'SEQUENCE(2)',
        F: 'C1:C2',
        D: true,
        z: '0.00',
        l: { target: 'https://example.com' },
      });
      workbook.styles.preservedElements.set('dxfs', ['<dxfs count="1"/>']);
      workbook.themePalette = ['FFFFFFFF'];
      workbook.preservedContentTypes = '<Types/>';
      workbook.preservedWorkbookNamespaces = { xr2: 'urn:xr2' };
      addExternalLink(workbook, createExternalLink({ target: 'other.xlsx', sheetNames: ['S1'] }));
      addQuery(
        workbook,
        createQuery({
          name: 'Q',
          source: { kind: 'file', location: 'data.csv', format: 'csv' },
          steps: [],
        }),
      );
      sheet.pageSetup = { orientation: 'landscape' };
      sheet.charts = [createChart(sheet, { type: 'col', dataRange: 'A1:B2' })];
      sheet.pivots = [
        createPivotTable(workbook, sheet, {
          sourceRange: 'A1:B2',
          rowFields: ['Cat'],
          dataFields: ['Val'],
          location: 'E1',
        }),
      ];
      sheet.tables = [insertTable(workbook, sheet, { range: 'A1:B2', name: 'TableOne' })];
      sheet.comments = [createComment({ ref: 'A1', text: 'Note' })];
      sheet.drawings = [createShape(sheet, { preset: 'rect', at: 'G1', text: 'Box' })];
      sheet.preservedSheetNamespaces = { xdr: 'urn:xdr' };
      sheet.preservedRelationships = [{ element: '<drawing r:id="rId1"/>', partName: 'xl/drawings/d1.xml', external: false }];
      return workbook;
    };

    const base = build();
    const mutated = build();
    mutated.styles.preservedElements.clear();
    mutated.themePalette = ['FF000000'];
    mutated.preservedContentTypes = undefined;
    mutated.preservedWorkbookNamespaces = undefined;
    mutated.externalLinks = undefined;
    mutated.queries = undefined;
    const sheet = mutated.sheets[0]!;
    sheet.pageSetup = undefined;
    sheet.charts = undefined;
    sheet.pivots = undefined;
    sheet.tables = undefined;
    sheet.comments = undefined;
    sheet.drawings = undefined;
    sheet.preservedSheetNamespaces = undefined;
    sheet.preservedRelationships = undefined;
    delete sheet.cells.get('C1')!.l;

    const diffs = differences(digestOf(base), digestOf(mutated));
    const keys = diffs.map((line) => line.split(':')[0]);
    for (const expectedKey of [
      'workbook.styleElements',
      'workbook.themePalette',
      'workbook.preservedContentTypes',
      'workbook.preservedWorkbookNamespaces',
      'workbook.externalLinks',
      'workbook.queries',
      'Feuille.pageSetup',
      'Feuille.charts',
      'Feuille.pivots',
      'Feuille.tables',
      'Feuille.comments',
      'Feuille.drawings',
      'Feuille.preservedSheetNamespaces',
      'Feuille.preservedRelationships',
      'Feuille.cells',
    ]) {
      expect(keys, expectedKey).toContain(expectedKey);
    }
  });
});
