/**
 * Does the comparison look at every field?
 *
 * The corpus harness is only as good as the comparison underneath it: a field the
 * comparison does not look at is a field whose loss nobody will ever see. Its
 * tests used to break one axis at a time, which is how the axes it knows about
 * were checked — and says nothing about the fields it forgot.
 *
 * These tests break **one field at a time**, in a workbook that states them all,
 * and require the comparison to say so. The lists are typed as
 * `Record<Exclude<keyof SheetModel, …>, …>`, so a field added to the model has to
 * be given either a way to be broken or a place among the ones deliberately not
 * compared, with the reason written beside it. Adding it to neither is a compile
 * error rather than a blind spot.
 */

import {
  addSheet,
  createEmptyWorkbook,
  internStyle,
  parseRange,
  setCellValue,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { compareWorkbooks, type Difference } from '../compare.js';

/**
 * Worksheet fields the comparison leaves alone, with the reason.
 *
 * `id` is identity, not content: a reader hands out fresh identifiers, so
 * comparing them would report a difference on every file read.
 */
const NOT_COMPARED_SHEET = ['id'] as const;

/**
 * Workbook fields the comparison leaves alone, with the reason.
 *
 * `id` is identity; `styles` is a table whose entries only matter through the
 * cells that use them, and those are compared resolved.
 */
const NOT_COMPARED_WORKBOOK = ['id', 'styles'] as const;

/** Worksheet fields that have to be compared, and how to make one differ. */
const BREAK_SHEET: Record<Exclude<keyof SheetModel, (typeof NOT_COMPARED_SHEET)[number]>, (sheet: SheetModel) => void> = {
  name: (sheet) => {
    sheet.name = 'Autre nom';
  },
  visibility: (sheet) => {
    sheet.visibility = sheet.visibility === 'hidden' ? 'visible' : 'hidden';
  },
  cells: (sheet) => {
    setCellValue(sheet, 'Z9', 'ajoutée');
  },
  merges: (sheet) => {
    sheet.merges.push(parseRange('E1:F1')!);
  },
  panes: (sheet) => {
    sheet.panes = { frozenRows: 3, frozenCols: 3 };
  },
  colWidths: (sheet) => {
    sheet.colWidths.set(10, 20);
  },
  rowHeights: (sheet) => {
    sheet.rowHeights.set(10, 20);
  },
  hiddenCols: (sheet) => {
    sheet.hiddenCols.add(11);
  },
  hiddenRows: (sheet) => {
    sheet.hiddenRows.add(12);
  },
  rowLevels: (sheet) => {
    sheet.rowLevels.set(13, 3);
  },
  colLevels: (sheet) => {
    sheet.colLevels.set(14, 3);
  },
  colStyles: (sheet) => {
    sheet.colStyles = new Map([[2, 0]]);
  },
  rowStyles: (sheet) => {
    sheet.rowStyles = new Map([[4, 0]]);
  },
  preservedSheetNamespaces: (sheet) => {
    sheet.preservedSheetNamespaces = undefined;
  },
  preservedElements: (sheet) => {
    sheet.preservedElements.set('sortState', ['<sortState/>']);
  },
  preservedRelationships: (sheet) => {
    sheet.preservedRelationships = [{ element: '<drawing r:id="rId2"/>', partName: 'xl/drawings/drawing2.xml', external: false }];
  },
  autoFilter: (sheet) => {
    sheet.autoFilter = parseRange('B2:E9')!;
  },
  tabColor: (sheet) => {
    sheet.tabColor = 'FF00FF00';
  },
  pageSetup: (sheet) => {
    sheet.pageSetup = { orientation: 'landscape', scale: 55 };
  },
  defaultColWidth: (sheet) => {
    sheet.defaultColWidth = 15;
  },
  defaultRowHeight: (sheet) => {
    sheet.defaultRowHeight = 15;
  },
  showGridLines: (sheet) => {
    sheet.showGridLines = sheet.showGridLines !== true;
  },
  zoomScale: (sheet) => {
    sheet.zoomScale = 100;
  },
  rightToLeft: (sheet) => {
    sheet.rightToLeft = sheet.rightToLeft !== true;
  },
  showZeros: (sheet) => {
    sheet.showZeros = sheet.showZeros !== true;
  },
  showFormulas: (sheet) => {
    sheet.showFormulas = sheet.showFormulas !== true;
  },
  showRowColHeaders: (sheet) => {
    sheet.showRowColHeaders = sheet.showRowColHeaders !== true;
  },
  viewMode: (sheet) => {
    sheet.viewMode = 'normal';
  },
  zoomScaleNormal: (sheet) => {
    sheet.zoomScaleNormal = 100;
  },
  zeroHeight: (sheet) => {
    sheet.zeroHeight = sheet.zeroHeight !== true;
  },
  baseColWidth: (sheet) => {
    sheet.baseColWidth = 8;
  },
  customHeight: (sheet) => {
    sheet.customHeight = sheet.customHeight !== true;
  },
  thickTop: (sheet) => {
    sheet.thickTop = sheet.thickTop !== true;
  },
  thickBottom: (sheet) => {
    sheet.thickBottom = sheet.thickBottom !== true;
  },
  preservedViewAttributes: (sheet) => {
    sheet.preservedViewAttributes = new Map([['showRuler', '1']]);
  },
  selections: (sheet) => {
    sheet.selections = [{ activeCell: 'B2', sqref: 'B2' }];
  },
  splitPanes: (sheet) => {
    sheet.splitPanes = { x: 2000, y: 1200, topLeftCell: 'C4' };
  },
  charts: (sheet) => {
    sheet.charts = [
      {
        id: 'chart-broken',
        type: 'col',
        showLegend: true,
        series: [{ values: 'A1:A2' }],
        editable: true,
        anchor: {
          kind: 'oneCell',
          from: { col: 5, row: 5, colOff: 0, rowOff: 0 },
          ext: { cx: 1_000_000, cy: 1_000_000 },
        },
      },
    ];
  },
  pivots: (sheet) => {
    sheet.pivots = [
      {
        id: 'pivot-broken',
        name: 'PivotBroken',
        cacheId: 99,
        sourceRef: 'A1:B2',
        location: 'F1',
        rowFields: ['A'],
        colFields: [],
        pageFields: [],
        dataFields: [{ name: 'B', aggregation: 'sum' }],
        editable: true,
      },
    ];
  },
  tables: (sheet) => {
    sheet.tables = [
      {
        id: 'table-broken',
        name: 'TableBroken',
        ref: 'J1:K3',
        columns: [{ name: 'A' }, { name: 'B' }],
        headerRow: true,
        totalsRow: false,
        styleName: 'TableStyleLight1',
      },
    ];
  },
  comments: (sheet) => {
    sheet.comments = [{ id: 'comment-broken', ref: 'C3', text: 'Note ajoutée' }];
  },
  drawings: (sheet) => {
    sheet.drawings = [
      {
        id: 'drawing-broken',
        kind: 'shape',
        name: 'Forme ajoutée',
        anchor: { kind: 'oneCell', from: { col: 20, row: 20, colOff: 0, rowOff: 0 }, ext: { cx: 100, cy: 100 } },
        shape: { preset: 'rect' },
      },
    ];
  },
  conditionalFormats: (sheet) => {
    sheet.conditionalFormats = [
      {
        id: 'cf-broken',
        sqref: 'A1:B2',
        kind: 'cellIs',
        priority: 1,
        operator: 'lessThan',
        formula1: '0',
        style: { fillColor: 'FF0000' },
      },
    ];
  },
  dataValidations: (sheet) => {
    sheet.dataValidations = [
      {
        id: 'dv-broken',
        sqref: 'A1:A5',
        type: 'whole',
        operator: 'greaterThan',
        formula1: '10',
      },
    ];
  },
  sparklines: (sheet) => {
    sheet.sparklines = [
      {
        id: 'spk-broken',
        cell: 'E5',
        dataRange: 'A1:D1',
        type: 'column',
      },
    ];
  },
  protection: (sheet) => {
    sheet.protection = { sheet: true, passwordHash: 'FFFF', allowSort: false };
  },
  threadedComments: (sheet) => {
    sheet.threadedComments = [
      {
        id: 'tc-broken',
        cell: 'D4',
        author: 'Bob',
        text: 'Modif',
        timestamp: '2026-12-10T11:00:00Z',
        replies: [],
      },
    ];
  },
  slicers: (sheet) => {
    sheet.slicers = [
      {
        id: 'sl-broken',
        name: 'Segment',
        pivotId: 'pivot-fixture',
        field: 'texte',
        selectedValues: ['autre'],
        anchor: { col: 8, row: 2, widthPx: 200, heightPx: 180 },
      },
    ];
  },
};

/** Workbook fields that have to be compared, and how to make one differ. */
const BREAK_WORKBOOK: Record<
  Exclude<keyof WorkbookModel, (typeof NOT_COMPARED_WORKBOOK)[number]>,
  (workbook: WorkbookModel) => void
> = {
  sheets: (workbook) => {
    addSheet(workbook, 'Troisième');
  },
  dateSystem: (workbook) => {
    workbook.dateSystem = workbook.dateSystem === '1904' ? '1900' : '1904';
  },
  activeSheet: (workbook) => {
    workbook.activeSheet = 0;
  },
  definedNames: (workbook) => {
    workbook.definedNames.push({ name: 'Autre', refersTo: "'Une'!$A$1" });
  },
  props: (workbook) => {
    workbook.props = { ...workbook.props, subject: 'Un sujet' };
  },
  preservedParts: (workbook) => {
    workbook.preservedParts.clear();
  },
  preservedContentTypes: (workbook) => {
    workbook.preservedContentTypes = undefined;
  },
  preservedWorkbookElements: (workbook) => {
    workbook.preservedWorkbookElements.clear();
  },
  preservedWorkbookNamespaces: (workbook) => {
    workbook.preservedWorkbookNamespaces = undefined;
  },
  preservedWorkbookRelationships: (workbook) => {
    workbook.preservedWorkbookRelationships = undefined;
  },
  externalLinks: (workbook) => {
    workbook.externalLinks = [
      { id: 'link-broken', target: 'autre.xlsx', sheetNames: ['Feuil1'], cache: [] },
    ];
  },
  queries: (workbook) => {
    workbook.queries = [
      {
        name: 'Cassée',
        source: { kind: 'file', location: 'autre.csv', format: 'csv' },
        steps: [],
        load: { sheet: 'Autre' },
      },
    ];
  },
  scripts: (workbook) => {
    workbook.scripts = [{ id: 's-broken', name: 'Broken', code: 'cf.log(2);' }];
  },
  themePalette: (workbook) => {
    workbook.themePalette = workbook.themePalette?.map((color, slot) => (slot === 4 ? 'FF000001' : color));
  },
};

/**
 * Builds a workbook that states every field of both types.
 *
 * @returns The workbook.
 */
function completeWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Une' });
  const first = workbook.sheets[0]!;
  setCellValue(first, 'A1', 'texte');
  setCellValue(first, 'B2', 42);
  first.merges.push(parseRange('C1:D1')!);
  first.panes = { frozenRows: 1, frozenCols: 2 };
  first.colWidths.set(0, 12.5);
  first.rowHeights.set(2, 22);
  first.hiddenCols.add(3);
  first.hiddenRows.add(4);
  first.rowLevels.set(5, 2);
  first.colLevels.set(6, 1);
  const defaultStyleIndex = internStyle(workbook.styles, { font: { italic: true } });
  first.colStyles = new Map([[2, defaultStyleIndex]]);
  first.rowStyles = new Map([[4, defaultStyleIndex]]);
  first.preservedElements.set('sheetProtection', ['<sheetProtection sheet="1"/>']);
  first.preservedSheetNamespaces = {
    xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  };
  first.preservedRelationships = [
    { element: '<drawing r:id="rId1"/>', partName: 'xl/drawings/drawing1.xml', external: false },
  ];
  first.autoFilter = parseRange('A1:D4')!;
  first.tabColor = 'FFFF0000';
  first.pageSetup = {
    orientation: 'landscape',
    paperSize: 9,
    scale: 80,
    margins: { left: 0.5, right: 0.5, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
    headerFooter: { oddHeader: '&CTitre', oddFooter: '&LPage &P sur &N' },
    printGridlines: true,
    rowBreaks: [20],
    colBreaks: [4],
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
  first.charts = [
    {
      id: 'chart-fixture',
      type: 'col',
      showLegend: true,
      series: [{ values: "'Une'!$B$2" }],
      editable: true,
      anchor: {
        kind: 'oneCell',
        from: { col: 4, row: 1, colOff: 0, rowOff: 0 },
        ext: { cx: 5_400_000, cy: 2_700_000 },
      },
    },
  ];
  first.pivots = [
    {
      id: 'pivot-fixture',
      name: 'PivotFixture',
      cacheId: 1,
      sourceRef: "'Une'!$A$1:$B$2",
      location: 'F1',
      rowFields: ['texte'],
      colFields: [],
      pageFields: [],
      dataFields: [{ name: 'Field2', aggregation: 'sum' }],
      editable: true,
    },
  ];
  first.tables = [
    {
      id: 'table-fixture',
      name: 'TableFixture',
      ref: 'H1:I3',
      columns: [{ name: 'H' }, { name: 'I', totalsRowFunction: 'sum' }],
      headerRow: true,
      totalsRow: false,
      styleName: 'TableStyleMedium2',
      showRowStripes: true,
    },
  ];
  first.comments = [{ id: 'comment-fixture', ref: 'B2', author: 'Moi', text: 'Une note', visible: true }];
  first.drawings = [
    {
      id: 'drawing-fixture',
      kind: 'shape',
      name: 'Forme',
      anchor: { kind: 'oneCell', from: { col: 12, row: 1, colOff: 0, rowOff: 0 }, ext: { cx: 1_828_800, cy: 914_400 } },
      shape: { preset: 'ellipse', fill: '4472C4', text: 'Forme' },
    },
  ];
  first.conditionalFormats = [
    {
      id: 'cf-fixture',
      sqref: 'B2:B3',
      kind: 'cellIs',
      priority: 1,
      operator: 'greaterThan',
      formula1: '10',
      style: { fillColor: 'D9EAD3', bold: true },
    },
  ];
  first.dataValidations = [
    {
      id: 'dv-fixture',
      sqref: 'A1:A2',
      type: 'list',
      formula1: '"Oui,Non"',
      showDropDown: true,
    },
  ];
  first.sparklines = [
    {
      id: 'spk-fixture',
      cell: 'E2',
      dataRange: 'B2:B3',
      type: 'line',
      color: '0B6E4F',
    },
  ];
  first.protection = { sheet: true, passwordHash: 'ABCD', allowSort: true };
  first.threadedComments = [
    {
      id: 'tc-fixture',
      cell: 'B2',
      author: 'Alice',
      text: 'Commentaire fil',
      timestamp: '2026-12-10T10:00:00Z',
      replies: [{ id: 'tcr-1', author: 'Bob', text: 'Reponse', timestamp: '2026-12-10T10:05:00Z' }],
    },
  ];
  first.slicers = [
    {
      id: 'sl-fixture',
      name: 'Filtre texte',
      pivotId: 'pivot-fixture',
      field: 'texte',
      anchor: { col: 7, row: 1, widthPx: 190, heightPx: 200 },
    },
  ];

  const second = addSheet(workbook, 'Deux');
  setCellValue(second, 'A1', 1);

  workbook.dateSystem = '1904';
  workbook.activeSheet = 1;
  workbook.definedNames.push({ name: 'Zone', refersTo: "'Une'!$A$1:$B$2" });
  workbook.props = { creator: 'Quelqu’un', description: 'Une description' };
  workbook.preservedParts.set('xl/charts/chart1.xml', new TextEncoder().encode('<c:chartSpace/>'));
  workbook.externalLinks = [
    { id: 'link-fixture', target: 'source.xlsx', sheetNames: ['Feuil1'], cache: [{ sheet: 'Feuil1', cells: [{ ref: 'A1', t: 'n', v: 12 }] }] },
  ];
  workbook.queries = [
    {
      name: 'Fixture',
      source: { kind: 'file', location: 'source.csv', format: 'csv' },
      steps: [{ kind: 'selectColumns', columns: ['A'] }],
      load: { sheet: 'Une' },
    },
  ];
  workbook.scripts = [{ id: 's-fixture', name: 'Auto', code: 'cf.log(1);' }];
  workbook.preservedContentTypes =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>' +
    '</Types>';
  workbook.preservedWorkbookElements.set('pivotCaches', ['<pivotCaches/>']);
  workbook.preservedWorkbookNamespaces = {
    xr2: 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
  };
  workbook.preservedWorkbookRelationships = [
    { element: '<pivotCache r:id="rId9"/>', partName: 'xl/pivotCache/pivotCacheDefinition1.xml', external: false },
  ];
  workbook.themePalette = ['FFFFFFFF', 'FF000000', 'FFE7E6E6', 'FF44546A', 'FF4472C4', 'FFED7D31', 'FFA5A5A5', 'FFFFC000', 'FF5B9BD5', 'FF70AD47', 'FF0563C1', 'FF954F72'];
  return workbook;
}

/**
 * Renders the differences found between two workbooks.
 *
 * @param differences Differences to render.
 * @returns One line per difference.
 */
function describeDifferences(differences: readonly Difference[]): string {
  return differences.map((difference) => `${difference.where}: ${difference.detail}`).join('\n');
}

describe('the comparison looks at every field', () => {
  it('states every field in the fixture, so that each one can be broken', () => {
    const workbook = completeWorkbook();
    for (const field of Object.keys(BREAK_SHEET) as (keyof SheetModel)[]) {
      expect(workbook.sheets[0]![field], `Feuille.${String(field)}`).not.toBeUndefined();
    }
    for (const field of Object.keys(BREAK_WORKBOOK) as (keyof WorkbookModel)[]) {
      expect(workbook[field], `classeur.${String(field)}`).not.toBeUndefined();
    }
  });

  for (const [field, breakIt] of Object.entries(BREAK_SHEET) as [keyof SheetModel, (sheet: SheetModel) => void][]) {
    it(`notices a change in ${String(field)}`, () => {
      const left = completeWorkbook();
      const right = completeWorkbook();
      breakIt(right.sheets[0]!);

      const differences = compareWorkbooks(left, right);

      expect(differences.length, `${String(field)} went unnoticed`).toBeGreaterThan(0);
    });
  }

  for (const [field, breakIt] of Object.entries(BREAK_WORKBOOK) as [
    keyof WorkbookModel,
    (workbook: WorkbookModel) => void,
  ][]) {
    it(`notices a change in the workbook's ${String(field)}`, () => {
      const left = completeWorkbook();
      const right = completeWorkbook();
      breakIt(right);

      const differences = compareWorkbooks(left, right);

      expect(differences.length, `${String(field)} went unnoticed:\n${describeDifferences(compareWorkbooks(right, left))}`).toBeGreaterThan(0);
    });
  }

  it('says nothing about an identifier, which a reader hands out again', () => {
    // Written down rather than left implicit: the two fields below are the only
    // ones the comparison ignores, and this is what ignoring them means.
    const left = completeWorkbook();
    const right = completeWorkbook();
    right.id = 'autre-classeur';
    right.sheets[0]!.id = 'autre-feuille';

    expect(describeDifferences(compareWorkbooks(left, right))).toBe('');
  });
});
