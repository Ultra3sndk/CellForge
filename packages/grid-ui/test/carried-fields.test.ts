/**
 * Every field the model carries, through the grid.
 *
 * The file layer is compared field by field by the corpus harness, and that
 * comparison is what has found most of this project's defects. The grid has no
 * such net: it rebuilds a document from a snapshot of what it can show, and a
 * field it forgets is lost by the most ordinary action there is — open a file,
 * touch a cell, save.
 *
 * This is that net. The fixture states **every** field of a worksheet and of a
 * workbook, the list of fields is checked against the type at compile time so a
 * field added to the model cannot slip past, and each field is compared before
 * and after the grid. Two of them were missing when this test was written: the
 * relationships that make a drawing reachable, and the auto-filter range.
 */

import { LocaleType, type IWorkbookData } from '@univerjs/core';
import {
  addSheet,
  createChart,
  createConditionalFormatRule,
  createDataValidation,
  createEmptyWorkbook,
  createSlicer,
  createSparkline,
  createThreadedComment,
  createComment,
  protectSheet,
  addExternalLink,
  addQuery,
  createExternalLink,
  createQuery,
  createScript,
  internStyle,
  setExternalCell,
  upsertScript,
  createImage,
  createShape,
  createPivotTable,
  insertTable,
  parseRange,
  resolveStyle,
  setCellValue,
  styleKey,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { fromUniverWorkbook, toUniverWorkbook } from '../src/univer-adapter.js';
import type { SizeUnit } from '../src/sizes.js';
import { withinRounding } from '../src/sizes.js';

/** A valid 1 × 1 PNG. */
const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (character) => character.charCodeAt(0),
);

/** Every field of a worksheet, so that a new one cannot go unnoticed. */
const SHEET_FIELDS = [
  'id',
  'name',
  'visibility',
  'cells',
  'merges',
  'panes',
  'colWidths',
  'rowHeights',
  'hiddenCols',
  'hiddenRows',
  'rowLevels',
  'colLevels',
  'colStyles',
  'rowStyles',
  'preservedElements',
  'preservedSheetNamespaces',
  'preservedRelationships',
  'autoFilter',
  'tabColor',
  'pageSetup',
  'defaultColWidth',
  'defaultRowHeight',
  'showGridLines',
  'zoomScale',
  'rightToLeft',
  'showZeros',
  'showFormulas',
  'showRowColHeaders',
  'viewMode',
  'zoomScaleNormal',
  'zeroHeight',
  'baseColWidth',
  'customHeight',
  'thickTop',
  'thickBottom',
  'preservedViewAttributes',
  'selections',
  'splitPanes',
  'charts',
  'pivots',
  'tables',
  'comments',
  'drawings',
  'conditionalFormats',
  'dataValidations',
  'sparklines',
  'protection',
  'threadedComments',
  'slicers',
] as const;

/** Every field of a workbook. */
const WORKBOOK_FIELDS = [
  'id',
  'sheets',
  'styles',
  'dateSystem',
  'activeSheet',
  'definedNames',
  'props',
  'preservedParts',
  'preservedContentTypes',
  'preservedWorkbookElements',
  'preservedWorkbookRelationships',
  'preservedWorkbookNamespaces',
  'themePalette',
  'externalLinks',
  'queries',
  'scripts',
] as const;

/**
 * Fails to compile when a field of the model is not in the lists above.
 *
 * A test can only check what it names, and a name list rots in silence: this is
 * what makes adding a field to `SheetModel` an error here until the fixture and
 * the comparison below say what the grid should do with it.
 */
type MissingFields = Exclude<keyof SheetModel, (typeof SHEET_FIELDS)[number]> | Exclude<keyof WorkbookModel, (typeof WORKBOOK_FIELDS)[number]>;
const EVERY_FIELD_IS_LISTED: [MissingFields] extends [never] ? true : never = true;

/**
 * Builds a workbook that states every field of both types.
 *
 * @returns The workbook.
 */
function completeWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Une' });
  const first = workbook.sheets[0]!;
  setCellValue(first, 'A1', 'texte');
  first.cells.get('A1')!.l = { target: 'https://example.com', tooltip: 'Lien' };
  setCellValue(first, 'B2', 42);
  first.cells.get('B2')!.z = '#,##0.00';
  first.merges.push(parseRange('C1:D1')!);
  first.panes = { frozenRows: 1, frozenCols: 2 };
  first.colWidths.set(0, 12.5);
  first.rowHeights.set(2, 22);
  first.hiddenCols.add(3);
  first.hiddenRows.add(4);
  first.rowLevels.set(5, 2);
  first.colLevels.set(6, 1);
  const defaultStyleIndex = internStyle(workbook.styles, { font: { bold: true }, protection: { locked: false } });
  first.colStyles = new Map([[2, defaultStyleIndex]]);
  first.rowStyles = new Map([[4, defaultStyleIndex]]);
  first.preservedElements.set('sheetProtection', ['<sheetProtection sheet="1"/>']);
  first.preservedSheetNamespaces = {
    xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  };
  first.preservedRelationships = [{ element: '<drawing r:id="rId1"/>', partName: 'xl/drawings/drawing1.xml', external: false }];
  first.autoFilter = parseRange('A1:D4')!;
  first.tabColor = 'FFFF0000';
  first.pageSetup = {
    orientation: 'landscape',
    paperSize: 9,
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
    headerFooter: { oddFooter: '&CPage &P' },
    rowBreaks: [20],
  };
  first.defaultColWidth = 12.5;
  first.defaultRowHeight = 18;
  first.showGridLines = false;
  first.zoomScale = 150;
  first.rightToLeft = true;
  first.showZeros = false;
  first.showFormulas = true;
  first.showRowColHeaders = false;
  first.viewMode = 'pageLayout';
  first.zoomScaleNormal = 120;
  first.zeroHeight = false;
  first.baseColWidth = 10;
  first.customHeight = true;
  first.thickTop = true;
  first.thickBottom = false;
  first.preservedViewAttributes = new Map([['showRuler', '0']]);
  first.selections = [{ pane: 'bottomRight', activeCell: 'C7', sqref: 'C7' }];
  first.splitPanes = { x: 2000, y: 1200, topLeftCell: 'C4', activePane: 'bottomRight' };
  setCellValue(first, 'A2', 1);
  setCellValue(first, 'A3', 2);
  first.charts = [createChart(first, { type: 'col', title: 'Histo', dataRange: 'A2:A3' })];
  setCellValue(first, 'B1', 'Val');
  setCellValue(first, 'B2', 10);
  setCellValue(first, 'B3', 20);
  first.pivots = [
    createPivotTable(workbook, first, {
      sourceRange: 'A1:B3',
      rowFields: ['texte'],
      dataFields: ['Val'],
      location: 'F1',
    }),
  ];
  setCellValue(first, 'H1', 'Col');
  setCellValue(first, 'H2', 1);
  setCellValue(first, 'H3', 2);
  first.tables = [insertTable(workbook, first, { range: 'H1:H3', name: 'TableFixture' })];
  first.comments = [createComment({ ref: 'B2', text: 'Une note', author: 'Moi', visible: true })];
  first.drawings = [
    createImage(first, { data: PNG_1X1, at: 'M2', description: 'Logo' }),
    createShape(first, { preset: 'ellipse', at: 'M10', fill: '4472C4', text: 'Forme' }),
  ];
  first.conditionalFormats = [
    createConditionalFormatRule(first, {
      sqref: 'B2:B3',
      kind: 'cellIs',
      operator: 'greaterThan',
      formula1: '10',
      style: { fillColor: 'D9EAD3', bold: true },
    }),
  ];
  first.dataValidations = [
    createDataValidation({
      sqref: 'A2:A3',
      type: 'list',
      formula1: '"Oui,Non"',
      showDropDown: true,
    }),
  ];
  first.sparklines = [
    createSparkline({
      cell: 'E2',
      dataRange: 'B2:B3',
      type: 'line',
      color: '0B6E4F',
    }),
  ];
  protectSheet(first, { password: 'secret', allowSort: true, allowAutoFilter: true });
  first.threadedComments = [
    createThreadedComment({
      cell: 'B2',
      author: 'Alice',
      text: 'Fil de discussion',
      timestamp: '2026-12-10T10:00:00Z',
    }),
  ];
  first.slicers = [
    createSlicer(workbook, first, {
      pivotId: first.pivots[0]!.id,
      field: 'texte',
      name: 'Filtre texte',
    }),
  ];

  const second = addSheet(workbook, 'Deux');
  setCellValue(second, 'A1', 1);
  second.visibility = 'hidden';

  workbook.dateSystem = '1904';
  workbook.activeSheet = 1;
  workbook.styles.preservedElements.set('dxfs', ['<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>']);
  workbook.definedNames.push({ name: 'Zone', refersTo: "'Une'!$A$1:$B$2" });
  workbook.themePalette = ['FFFFFFFF', 'FF000000', 'FFE7E6E6', 'FF44546A', 'FF4472C4', 'FFED7D31', 'FFA5A5A5', 'FFFFC000', 'FF5B9BD5', 'FF70AD47', 'FF0563C1', 'FF954F72'];
  workbook.props = { creator: 'Quelqu’un', description: 'Une description' };
  workbook.preservedParts.set('xl/charts/chart1.xml', new TextEncoder().encode('<c:chartSpace/>'));
  const link = createExternalLink({ target: 'source.xlsx', sheetNames: ['Feuil1'] });
  setExternalCell(link, 'Feuil1', 'A1', 12);
  addExternalLink(workbook, link);
  addQuery(
    workbook,
    createQuery({
      name: 'Ventes',
      source: { kind: 'file', location: 'ventes.csv', format: 'csv' },
      steps: [{ kind: 'selectColumns', columns: ['A'] }],
    }),
  );
  upsertScript(workbook, createScript({ name: 'Format', code: 'cf.log("ok");' }));
  workbook.preservedContentTypes = '<Types/>';
  workbook.preservedWorkbookElements.set('pivotCaches', ['<pivotCaches/>']);
  workbook.preservedWorkbookNamespaces = {
    xr2: 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
  };
  workbook.preservedWorkbookRelationships = [
    { element: '<pivotCache r:id="rId9"/>', partName: 'xl/pivotCache/pivotCacheDefinition1.xml', external: false },
  ];
  return workbook;
}

/** Fields whose value goes through pixels, and the unit their rounding is stated in. */
const ROUNDED_FIELDS = new Map<string, SizeUnit>([
  ['rowHeights', 'points'],
  ['defaultRowHeight', 'points'],
  ['colWidths', 'characters'],
  ['defaultColWidth', 'characters'],
]);

/**
 * Compares a size that went through pixels.
 *
 * Univer sizes rows and columns in pixels, and the format states them in points
 * and characters: a size comes back within the rounding that conversion costs,
 * which is documented as an accepted asymmetry. What is asserted here is that the
 * value is still there, with the right keys, and that nothing moved further than
 * half a pixel — the same bound the model comparison uses, in the unit the field
 * is stated in. It used to be "within half a unit of either kind", which for a
 * column width is nearly four pixels: enough for a loss to pass as rounding.
 *
 * @param kind Field being compared, for the message.
 * @param unit Unit the field is stated in.
 * @param before Value the model held.
 * @param after Value that came back.
 */
function expectSameSize(kind: string, unit: SizeUnit, before: unknown, after: unknown): void {
  const pairs = (value: unknown): [string, number][] =>
    value instanceof Map ? [...value].map(([key, size]) => [String(key), Number(size)]) : [['', Number(value)]];
  const left = pairs(before).sort();
  const right = pairs(after).sort();

  expect(right.map(([key]) => key), kind).toEqual(left.map(([key]) => key));
  left.forEach(([key, size], index) => {
    const back = right[index]![1];
    expect(withinRounding(size, back, unit), `${kind} ${key} (${String(size)} → ${String(back)})`).toBe(true);
  });
}

/**
 * Renders any model value in a form two of them can be compared in.
 *
 * Sorted where the order is not part of what the value means, so that a map or a
 * set that came back whole is not reported as different because it was rebuilt.
 *
 * @param value Value to render.
 * @returns Its comparable form.
 */
function render(value: unknown): string {
  if (value === undefined) return 'absent';
  if (value instanceof Map) return JSON.stringify([...value].sort(([left], [right]) => String(left).localeCompare(String(right))));
  if (value instanceof Set) return JSON.stringify([...value].sort((left, right) => String(left).localeCompare(String(right))));
  return JSON.stringify(value);
}

/**
 * Renders the cells of a sheet, with the style each one resolves to.
 *
 * The style *index* is not compared: the table is rebuilt on every read, so an
 * index that moved says nothing. What the cell looks like is compared instead,
 * which is what a reader would notice.
 *
 * @param model Workbook the sheet belongs to.
 * @param sheet Sheet to render.
 * @returns A comparable form of its cells.
 */
function renderCells(model: WorkbookModel, sheet: SheetModel): string {
  return JSON.stringify(
    [...sheet.cells]
      .map(([key, cell]) => [
        key,
        cell.t,
        cell.v ?? null,
        cell.f ?? null,
        cell.F ?? null,
        cell.D ?? null,
        cell.z ?? null,
        cell.l ?? null,
        styleKey(resolveStyle(model, cell.s)),
      ])
      .sort(),
  );
}

describe('the fixture', () => {
  it('states every field the model names', () => {
    // A field left out of the fixture is a field the comparison below cannot see
    // a loss of, so the fixture is checked before it is used.
    expect(EVERY_FIELD_IS_LISTED).toBe(true);
    const workbook = completeWorkbook();
    const sheet = workbook.sheets[0]!;
    for (const field of SHEET_FIELDS) {
      expect(sheet[field], `Feuille.${field}`).not.toBeUndefined();
    }
    for (const field of WORKBOOK_FIELDS) {
      expect(workbook[field], `classeur.${field}`).not.toBeUndefined();
    }
    expect(workbook.styles.preservedElements.size).toBeGreaterThan(0);
  });
});

describe('every field through the grid', () => {
  const workbook = completeWorkbook();
  const snapshot = toUniverWorkbook(workbook, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;
  const back = fromUniverWorkbook(snapshot, { previous: workbook });

  for (const field of SHEET_FIELDS) {
    it(`gives back ${field}`, () => {
      const first = workbook.sheets[0]!;
      const second = back.sheets[0]!;
      const unit = ROUNDED_FIELDS.get(field);
      if (unit !== undefined) {
        expectSameSize(field, unit, first[field], second[field]);
        return;
      }
      const renderStyleMap = (model: WorkbookModel, map: Map<number, number> | undefined): string =>
        map === undefined
          ? 'absent'
          : JSON.stringify(
              [...map]
                .sort(([left], [right]) => left - right)
                .map(([index, styleIndex]) => [index, styleKey(resolveStyle(model, styleIndex))]),
            );
      const rendered =
        field === 'cells'
          ? renderCells(back, second)
          : field === 'colStyles' || field === 'rowStyles'
            ? renderStyleMap(back, second[field])
            : render(second[field]);
      const expected =
        field === 'cells'
          ? renderCells(workbook, first)
          : field === 'colStyles' || field === 'rowStyles'
            ? renderStyleMap(workbook, first[field])
            : render(first[field]);

      expect(rendered).toBe(expected);
    });
  }

  for (const field of WORKBOOK_FIELDS) {
    it(`gives back the workbook's ${field}`, () => {
      // The sheets are compared one field at a time above, and the style table is
      // rebuilt on every read: what is compared here is the names of the sheets,
      // and the fact that every style a cell uses is still there.
      if (field === 'sheets') {
        expect(back.sheets.map((sheet) => sheet.name)).toEqual(workbook.sheets.map((sheet) => sheet.name));
        return;
      }
      if (field === 'styles') {
        expect(renderCells(back, back.sheets[0]!)).toBe(renderCells(workbook, workbook.sheets[0]!));
        expect(render(back.styles.preservedElements)).toBe(render(workbook.styles.preservedElements));
        expect(back.styles.preservedElements).not.toBe(workbook.styles.preservedElements);
        expect(back.styles.preservedElements.get('dxfs')).not.toBe(workbook.styles.preservedElements.get('dxfs'));
        return;
      }
      expect(render(back[field])).toBe(render(workbook[field]));
    });
  }

  it('defensively clones workbook metadata collections rather than sharing references', () => {
    expect(back.definedNames).not.toBe(workbook.definedNames);
    expect(back.definedNames[0]).not.toBe(workbook.definedNames[0]);
    expect(back.props).not.toBe(workbook.props);
    expect(back.preservedWorkbookElements).not.toBe(workbook.preservedWorkbookElements);
    expect(back.preservedWorkbookElements.get('pivotCaches')).not.toBe(
      workbook.preservedWorkbookElements.get('pivotCaches'),
    );
    expect(back.preservedWorkbookRelationships).not.toBe(workbook.preservedWorkbookRelationships);
    expect(back.preservedWorkbookRelationships?.[0]).not.toBe(workbook.preservedWorkbookRelationships?.[0]);
  });

  it('keeps the sheets in order', () => {
    expect(back.sheets.map((sheet) => sheet.name)).toEqual(['Une', 'Deux']);
  });

  it('preserves zero defaultRowHeight and defaultColWidth when Univer substitutes its built-in fallback', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Zero' });
    wb.sheets[0]!.defaultRowHeight = 0;
    wb.sheets[0]!.defaultColWidth = 0;
    const snapshot = toUniverWorkbook(wb, { locale: LocaleType.FR_FR, appVersion: '0' }) as IWorkbookData;
    const sheetId = Object.keys(snapshot.sheets)[0]!;
    // Simulate Univer 1.6.2 clamping falsy 0 to 24px (18pt) / 88px.
    snapshot.sheets[sheetId]!.defaultRowHeight = 24;
    snapshot.sheets[sheetId]!.defaultColumnWidth = 88;
    const restored = fromUniverWorkbook(snapshot, { previous: wb });
    expect(restored.sheets[0]!.defaultRowHeight).toBe(0);
    expect(restored.sheets[0]!.defaultColWidth).toBe(0);
  });
});
