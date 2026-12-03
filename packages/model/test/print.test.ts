/**
 * Page setup, print areas, headers and footers, and the pages a print produces.
 */

import { describe, expect, it } from 'vitest';

import {
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  applyMarginPreset,
  cloneWorkbook,
  columnWidthPoints,
  computePrintLayout,
  createEmptyWorkbook,
  formatAreaReference,
  getPageSetup,
  getPrintArea,
  getPrintTitles,
  headerFooterFor,
  insertPageBreak,
  paperSizeByCode,
  parseAreaReference,
  parseHeaderFooter,
  parseRange,
  removePageBreak,
  renameSheet,
  renderHeaderFooter,
  resolvePaper,
  rowHeightPoints,
  setCellValue,
  setPageSetup,
  setPrintArea,
  setPrintTitles,
  validatePageSetup,
  type PrintPage,
  type SheetModel,
  type WorkbookModel,
} from '../src/index.js';

/**
 * A sheet of `rows` × `columns` numbers: columns of 10 characters (75 px, 56.25 pt)
 * and rows of 20 pt. On A4 with Excel's normal margins a page holds 8 columns and
 * 36 rows (494.5 × 733.9 pt of room).
 */
function grid(rows: number, columns: number): { workbook: WorkbookModel; sheet: SheetModel } {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Données' });
  const sheet = workbook.sheets[0]!;
  sheet.defaultColWidth = 10;
  sheet.defaultRowHeight = 20;
  for (let row = 0; row < rows; row += 1) {
    for (let column = 0; column < columns; column += 1) {
      setCellValue(sheet, `${String.fromCharCode(65 + column)}${row + 1}`, row * columns + column);
    }
  }
  return { workbook, sheet };
}

const NOW = new Date(2026, 1, 3, 4, 5, 6);

/** Compact description of a page: its cells and its titles. */
const describePage = (page: PrintPage): string => {
  const { start, end } = page.range;
  const range = `r${start.row}-${end.row} c${start.col}-${end.col}`;
  const titles = [page.titleRows ? `rows ${page.titleRows.start}-${page.titleRows.end}` : '', page.titleColumns ? `cols ${page.titleColumns.start}-${page.titleColumns.end}` : '']
    .filter(Boolean)
    .join(' ');
  return titles === '' ? range : `${range} +${titles}`;
};

describe('sizes', () => {
  it('measures columns and rows as the grid does, hidden ones as nothing', () => {
    const { sheet } = grid(2, 2);
    expect(columnWidthPoints(sheet, 0)).toBe(56.25);
    sheet.colWidths.set(1, 20);
    expect(columnWidthPoints(sheet, 1)).toBe(108.75);
    sheet.hiddenCols.add(0);
    sheet.hiddenRows.add(0);
    sheet.rowHeights.set(1, 33);
    expect([columnWidthPoints(sheet, 0), rowHeightPoints(sheet, 0), rowHeightPoints(sheet, 1)]).toEqual([0, 0, 33]);

    // Non-positive or non-finite dimensions clamp to zero.
    sheet.colWidths.set(2, 0);
    sheet.colWidths.set(3, -10);
    sheet.colWidths.set(4, Number.NaN);
    sheet.rowHeights.set(2, -5);
    sheet.rowHeights.set(3, Number.POSITIVE_INFINITY);
    expect([
      columnWidthPoints(sheet, 2),
      columnWidthPoints(sheet, 3),
      columnWidthPoints(sheet, 4),
      rowHeightPoints(sheet, 2),
      rowHeightPoints(sheet, 3),
    ]).toEqual([0, 0, 0, 0, 0]);
  });
});

describe('paper', () => {
  it('knows the common sizes and turns them with the orientation', () => {
    expect(paperSizeByCode(9)).toMatchObject({ name: 'A4' });
    expect(paperSizeByCode(1)).toMatchObject({ name: 'Letter', widthPoints: 612, heightPoints: 792 });
    const a4 = resolvePaper(undefined);
    expect([a4.name, a4.orientation, Math.round(a4.widthPoints), Math.round(a4.heightPoints), a4.known]).toEqual(['A4', 'portrait', 595, 842, true]);
    const landscape = resolvePaper({ paperSize: 8, orientation: 'landscape' });
    expect([landscape.name, Math.round(landscape.widthPoints), Math.round(landscape.heightPoints)]).toEqual(['A3', 1191, 842]);
  });

  it('falls back to A4 for a code it does not know and says so', () => {
    expect(resolvePaper({ paperSize: 118 })).toMatchObject({ name: 'A4', known: false });
  });
});

describe('setPageSetup', () => {
  it('merges a patch, removes what is set to undefined and drops an empty setup', () => {
    const { sheet } = grid(1, 1);
    expect(getPageSetup(sheet)).toEqual({});
    setPageSetup(sheet, { orientation: 'landscape', scale: 80 });
    setPageSetup(sheet, { paperSize: 9 });
    expect(sheet.pageSetup).toEqual({ orientation: 'landscape', scale: 80, paperSize: 9 });
    setPageSetup(sheet, { scale: undefined, orientation: undefined, paperSize: undefined });
    expect(sheet.pageSetup).toBeUndefined();
  });

  it('refuses a patch that makes the setup unusable and changes nothing', () => {
    const { sheet } = grid(1, 1);
    setPageSetup(sheet, { scale: 100 });
    expect(() => setPageSetup(sheet, { scale: 5 })).toThrow(/scale is a whole percentage from 10 to 400/);
    expect(() => setPageSetup(sheet, { orientation: 'sideways' as never })).toThrow(/portrait or landscape/);
    expect(() => setPageSetup(sheet, { margins: { left: -1, right: 0, top: 0, bottom: 0, header: 0, footer: 0 } })).toThrow(/left margin/);
    expect(() => setPageSetup(sheet, { rowBreaks: [5, 5] })).toThrow(/strictly ascending/);
    expect(() => setPageSetup(sheet, { colBreaks: [0] })).toThrow(/from 1 to/);
    expect(() => setPageSetup(sheet, { headerFooter: { oddHeader: 'x'.repeat(256) } })).toThrow(/255 characters/);
    expect(() => setPageSetup(sheet, { nonsense: 1 } as never)).toThrow(/Unknown page setup field/);
    expect(sheet.pageSetup).toEqual({ scale: 100 });
    expect(validatePageSetup({ scale: 100, fitToWidth: 0, firstPageNumber: -3 })).toEqual([]);
  });

  it('applies the margin presets and keeps manual breaks sorted and removable', () => {
    const { sheet } = grid(1, 1);
    applyMarginPreset(sheet, 'wide');
    expect(sheet.pageSetup?.margins).toEqual({ left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 });
    applyMarginPreset(sheet, 'narrow');
    expect(sheet.pageSetup?.margins?.left).toBe(0.25);

    insertPageBreak(sheet, 'row', 30);
    insertPageBreak(sheet, 'row', 10);
    insertPageBreak(sheet, 'row', 10);
    insertPageBreak(sheet, 'col', 4);
    expect(sheet.pageSetup).toMatchObject({ rowBreaks: [10, 30], colBreaks: [4] });
    expect(removePageBreak(sheet, 'row', 10)).toBe(true);
    expect(removePageBreak(sheet, 'row', 10)).toBe(false);
    expect(removePageBreak(sheet, 'col', 4)).toBe(true);
    expect(sheet.pageSetup?.colBreaks).toBeUndefined();
    expect(sheet.pageSetup?.rowBreaks).toEqual([30]);
  });

  it('travels with a clone of the workbook, independently', () => {
    const { workbook, sheet } = grid(1, 1);
    setPageSetup(sheet, { margins: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 }, rowBreaks: [3], headerFooter: { oddHeader: '&CTitre' } });
    const copy = cloneWorkbook(workbook);
    expect(copy.sheets[0]!.pageSetup).toEqual(sheet.pageSetup);
    copy.sheets[0]!.pageSetup!.rowBreaks!.push(9);
    copy.sheets[0]!.pageSetup!.margins!.left = 2;
    expect(sheet.pageSetup).toMatchObject({ rowBreaks: [3], margins: { left: 1 } });

    // getPageSetup returns a defensive clone so direct mutations cannot bypass validation.
    const view = getPageSetup(sheet);
    view.scale = -50;
    view.rowBreaks!.push(999);
    view.margins!.left = -10;
    expect(sheet.pageSetup).toMatchObject({ rowBreaks: [3], margins: { left: 1 } });
    expect(sheet.pageSetup?.scale).toBeUndefined();
  });
});

describe('print area and titles', () => {
  it('reads and writes references with or without sheet, dollars, rows and columns', () => {
    expect(parseAreaReference("'Q1 2026'!$A$1:$C$5")).toEqual(parseRange('A1:C5'));
    expect(parseAreaReference('b2')).toEqual(parseRange('B2'));
    expect(parseAreaReference('Feuil1!$1:$3')).toEqual({ start: { row: 0, col: 0 }, end: { row: 2, col: MAX_COLUMN_INDEX } });
    expect(parseAreaReference('$B:$C')).toEqual({ start: { row: 0, col: 1 }, end: { row: MAX_ROW_INDEX, col: 2 } });
    expect(parseAreaReference('nonsense')).toBeUndefined();
    expect(parseAreaReference('A0')).toBeUndefined();
    expect(parseAreaReference('01:05')).toBeUndefined();
    expect(parseAreaReference('A01:B02')).toBeUndefined();
    expect(parseAreaReference('$$A1$')).toBeUndefined();
    expect(parseAreaReference('$1$:$5')).toBeUndefined();
    expect(parseAreaReference('Other!$A$1:$B$2', 'Data')).toBeUndefined();
    expect(parseAreaReference('data!$A$1:$B$2', 'Data')).toEqual(parseRange('A1:B2'));
    expect(parseAreaReference('[1]Data!$A$1:$B$2')).toBeUndefined();

    expect(formatAreaReference('Feuil1', parseRange('A1:C5')!)).toBe('Feuil1!$A$1:$C$5');
    expect(formatAreaReference("L'an", parseRange('B2')!)).toBe("'L''an'!$B$2");
    expect(formatAreaReference('Feuil1', { start: { row: 0, col: 0 }, end: { row: 2, col: MAX_COLUMN_INDEX } })).toBe('Feuil1!$1:$3');
    expect(formatAreaReference('Feuil1', { start: { row: 0, col: 1 }, end: { row: MAX_ROW_INDEX, col: 2 } })).toBe('Feuil1!$B:$C');
    expect(() =>
      formatAreaReference('Feuil1', { start: { row: -1, col: 0 }, end: { row: 2, col: MAX_COLUMN_INDEX } }),
    ).toThrow(RangeError);
    expect(() =>
      formatAreaReference('Feuil1', { start: { row: 0, col: 0 }, end: { row: MAX_ROW_INDEX + 1, col: 0 } }),
    ).toThrow(RangeError);
  });

  it('keeps the print area as a sheet-scoped defined name', () => {
    const { workbook, sheet } = grid(5, 5);
    expect(getPrintArea(workbook, sheet)).toBeUndefined();
    setPrintArea(workbook, sheet, [parseRange('A1:B2')!, parseRange('D4:E5')!]);
    expect(workbook.definedNames).toEqual([{ name: '_xlnm.Print_Area', refersTo: "'Données'!$A$1:$B$2,'Données'!$D$4:$E$5", sheetId: sheet.id }]);
    expect(getPrintArea(workbook, sheet)).toEqual([parseRange('A1:B2'), parseRange('D4:E5')]);
    setPrintArea(workbook, sheet, [parseRange('A1:C3')!]);
    expect(workbook.definedNames).toHaveLength(1);
    setPrintArea(workbook, sheet, undefined);
    expect(workbook.definedNames).toEqual([]);
  });

  it('does not mix the print areas of two sheets', () => {
    const { workbook, sheet } = grid(2, 2);
    const other = { ...sheet, id: 'other', name: 'Autre' } as SheetModel;
    workbook.sheets.push(other);
    setPrintArea(workbook, other, [parseRange('A1')!]);
    expect(getPrintArea(workbook, sheet)).toBeUndefined();
    expect(getPrintArea(workbook, other)).toEqual([parseRange('A1')]);
  });

  it('keeps the titles, columns first as Excel writes them', () => {
    const { workbook, sheet } = grid(5, 5);
    setPrintTitles(workbook, sheet, { rows: { start: 0, end: 1 }, columns: { start: 0, end: 0 } });
    expect(workbook.definedNames[0]).toMatchObject({ name: '_xlnm.Print_Titles', refersTo: "'Données'!$A:$A,'Données'!$1:$2" });
    expect(getPrintTitles(workbook, sheet)).toEqual({ rows: { start: 0, end: 1 }, columns: { start: 0, end: 0 } });
    setPrintTitles(workbook, sheet, { rows: { start: 2, end: 2 } });
    expect(getPrintTitles(workbook, sheet)).toEqual({ rows: { start: 2, end: 2 } });
    setPrintTitles(workbook, sheet, {});
    expect(getPrintTitles(workbook, sheet)).toBeUndefined();
    expect(workbook.definedNames).toEqual([]);
    expect(() => setPrintTitles(workbook, sheet, { rows: { start: -1, end: 2 } })).toThrow(RangeError);
    expect(() => setPrintTitles(workbook, sheet, { columns: { start: 0, end: MAX_COLUMN_INDEX + 1 } })).toThrow(RangeError);

    // A print area naming another sheet is ignored rather than silently adopted.
    workbook.definedNames.push({ name: '_xlnm.Print_Area', refersTo: 'Other!$A$1:$B$2', sheetId: sheet.id });
    expect(getPrintArea(workbook, sheet)).toBeUndefined();
  });

  it('follows a sheet that is renamed', () => {
    const { workbook, sheet } = grid(5, 5);
    setPrintArea(workbook, sheet, [parseRange('A1:B2')!]);
    setPrintTitles(workbook, sheet, { rows: { start: 0, end: 0 } });
    renameSheet(workbook, sheet.id, 'Ventes');
    expect(workbook.definedNames.map((name) => name.refersTo)).toEqual(['Ventes!$A$1:$B$2', 'Ventes!$1:$1']);
  });
});

describe('headers and footers', () => {
  it('splits sections, the center being the one before any code', () => {
    expect(parseHeaderFooter('&LGauche&CMilieu&RDroite')).toEqual({ left: 'Gauche', center: 'Milieu', right: 'Droite' });
    expect(parseHeaderFooter('Seul')).toEqual({ left: '', center: 'Seul', right: '' });
    expect(parseHeaderFooter('&RPage &P')).toEqual({ left: '', center: '', right: 'Page &P' });
    expect(parseHeaderFooter('')).toEqual({ left: '', center: '', right: '' });
  });

  it('resolves the codes for the page and drops the styling ones', () => {
    const context = { page: 3, pages: 12, sheetName: 'Ventes', fileName: 'budget.xlsx', now: NOW };
    expect(renderHeaderFooter('&LPage &P / &N&C&A&R&F', context)).toEqual({ left: 'Page 3 / 12', center: 'Ventes', right: 'budget.xlsx' });
    expect(renderHeaderFooter('&C&"Arial,Bold"&14Titre&K00FF00 &B&Ugras&U', context).center).toBe('Titre gras');
    expect(renderHeaderFooter('&C&D &T', context).center).toBe('2026-02-03 04:05:06');
    expect(renderHeaderFooter('&CR&&D &P/&+1/&-2', context).center).toBe('R&D 3/4/1');
    expect(renderHeaderFooter('&C&P+5 / &P-2', context).center).toBe('8 / 1');
    expect(renderHeaderFooter('&C&Z&F', context).center).toBe('budget.xlsx');
    expect(renderHeaderFooter('&C&Z&F', { ...context, filePath: '/docs/' }).center).toBe('/docs/budget.xlsx');
    expect(renderHeaderFooter('&lpage &p+1/&n&c&a&r&f &d &t', context)).toEqual({
      left: 'page 4/12',
      center: 'Ventes',
      right: 'budget.xlsx 2026-02-03 04:05:06',
    });
    expect(renderHeaderFooter(undefined, context)).toEqual({ left: '', center: '', right: '' });
  });

  it('chooses the first, the even or the odd text', () => {
    const setup = {
      oddHeader: 'impair',
      evenHeader: 'pair',
      firstHeader: 'premier',
      oddFooter: 'pied impair',
      evenFooter: 'pied pair',
      firstFooter: 'pied premier',
    };
    expect(headerFooterFor(undefined, 0, 1)).toEqual({ header: undefined, footer: undefined });
    expect(headerFooterFor(setup, 0, 1).header).toBe('impair');
    expect(headerFooterFor({ ...setup, differentOddEven: true }, 1, 2)).toEqual({ header: 'pair', footer: 'pied pair' });
    expect(headerFooterFor({ ...setup, differentOddEven: true }, 2, 3).header).toBe('impair');
    expect(headerFooterFor({ ...setup, differentFirst: true, differentOddEven: true }, 0, 1).header).toBe('premier');
  });
});

describe('computePrintLayout', () => {
  it('cuts a sheet into pages, down then over', () => {
    const { workbook, sheet } = grid(100, 10);
    const layout = computePrintLayout(workbook, sheet, { now: NOW });
    expect(layout.paper).toMatchObject({ name: 'A4', orientation: 'portrait' });
    expect(layout.scale).toBe(100);
    expect(layout.pageCount).toBe(6);
    expect(layout.pages.map(describePage)).toEqual([
      'r0-35 c0-7',
      'r36-71 c0-7',
      'r72-99 c0-7',
      'r0-35 c8-9',
      'r36-71 c8-9',
      'r72-99 c8-9',
    ]);
    expect(layout.pages.map((page) => page.number)).toEqual([1, 2, 3, 4, 5, 6]);
    expect(layout.warnings).toEqual([]);
  });

  it('can number over then down', () => {
    const { workbook, sheet } = grid(100, 10);
    setPageSetup(sheet, { pageOrder: 'overThenDown' });
    expect(computePrintLayout(workbook, sheet).pages.map(describePage).slice(0, 4)).toEqual([
      'r0-35 c0-7',
      'r0-35 c8-9',
      'r36-71 c0-7',
      'r36-71 c8-9',
    ]);
  });

  it('prints what the scale lets fit, and swaps the paper in landscape', () => {
    const { workbook, sheet } = grid(100, 10);
    setPageSetup(sheet, { scale: 50 });
    const half = computePrintLayout(workbook, sheet);
    expect(half.pages.map(describePage)).toEqual(['r0-72 c0-9', 'r73-99 c0-9']);

    setPageSetup(sheet, { scale: undefined, orientation: 'landscape' });
    const landscape = computePrintLayout(workbook, sheet);
    // 841.9 - 100.8 = 741.1 pt across: 13 columns; 595.3 - 108 = 487.3 pt down: 24 rows.
    expect(landscape.pages[0]!.range.end).toEqual({ row: 23, col: 9 });
  });

  it('honours the margins', () => {
    const { workbook, sheet } = grid(100, 10);
    applyMarginPreset(sheet, 'narrow');
    const layout = computePrintLayout(workbook, sheet);
    // 595.3 - 36 = 559.3 pt across: 9 columns of 56.25.
    expect(layout.pages[0]!.range.end.col).toBe(8);
    expect(layout.margins.left).toBe(0.25);
  });

  it('starts a new page at a manual break, until the sheet is fitted', () => {
    const { workbook, sheet } = grid(100, 10);
    setPageSetup(sheet, { rowBreaks: [10], colBreaks: [4] });
    expect(computePrintLayout(workbook, sheet).pages.map(describePage).slice(0, 4)).toEqual([
      'r0-9 c0-3',
      'r10-45 c0-3',
      'r46-81 c0-3',
      'r82-99 c0-3',
    ]);
    setPageSetup(sheet, { fitToPage: true, fitToWidth: 1, fitToHeight: 0 });
    expect(computePrintLayout(workbook, sheet).pages.every((page) => page.range.start.col === 0)).toBe(true);
  });

  it('fits the sheet to a number of pages with the largest scale that works', () => {
    const { workbook, sheet } = grid(100, 10);
    setPageSetup(sheet, { fitToPage: true, fitToWidth: 1, fitToHeight: 1, scale: 200 });
    const one = computePrintLayout(workbook, sheet);
    expect(one.fitted).toBe(true);
    expect(one.scale).toBe(36); // 2000 pt tall * 0.36 = 720 <= 733.9; 37 % is 740
    expect(one.pageCount).toBe(1);

    setPageSetup(sheet, { fitToHeight: 0 });
    const wide = computePrintLayout(workbook, sheet);
    expect(wide.scale).toBe(87); // 562.5 pt wide * 0.87 = 489.4 <= 494.5; 88 % is 495
    expect(wide.pages.map(describePage)).toEqual(['r0-41 c0-9', 'r42-83 c0-9', 'r84-99 c0-9']);

    const small = grid(3, 3);
    setPageSetup(small.sheet, { fitToPage: true });
    expect(computePrintLayout(small.workbook, small.sheet).scale).toBe(100); // never enlarged
  });

  it('says when even the smallest scale does not fit', () => {
    const { workbook, sheet } = grid(2000, 2);
    setPageSetup(sheet, { fitToPage: true, fitToWidth: 1, fitToHeight: 1 });
    const layout = computePrintLayout(workbook, sheet);
    expect(layout.scale).toBe(10);
    expect(layout.warnings.map((warning) => warning.code)).toEqual(['fitImpossible']);
  });

  it('repeats the titles on the pages that come after them', () => {
    const { workbook, sheet } = grid(100, 10);
    setPrintTitles(workbook, sheet, { rows: { start: 0, end: 0 }, columns: { start: 0, end: 0 } });
    const layout = computePrintLayout(workbook, sheet);
    // Titles take a row and a column: pages after the first hold 35 rows / 7 columns of their own.
    expect(layout.pages.map(describePage)).toEqual([
      'r0-35 c0-7',
      'r36-70 c0-7 +rows 0-0',
      'r71-99 c0-7 +rows 0-0',
      'r0-35 c8-9 +cols 0-0',
      'r36-70 c8-9 +rows 0-0 cols 0-0',
      'r71-99 c8-9 +rows 0-0 cols 0-0',
    ]);
  });

  it('prints the print areas, each on its own pages, and clamps whole rows to the used range', () => {
    const { workbook, sheet } = grid(10, 6);
    setPrintArea(workbook, sheet, [parseRange('B2:C3')!, parseRange('E5:F6')!]);
    const layout = computePrintLayout(workbook, sheet);
    expect(layout.pages.map((page) => [page.area, describePage(page)])).toEqual([
      [0, 'r1-2 c1-2'],
      [1, 'r4-5 c4-5'],
    ]);

    setPrintArea(workbook, sheet, [parseAreaReference('$1:$3')!]);
    expect(computePrintLayout(workbook, sheet).pages.map(describePage)).toEqual(['r0-2 c0-5']);
  });

  it('skips hidden rows and columns when filling a page', () => {
    const { workbook, sheet } = grid(100, 10);
    for (let row = 0; row < 40; row += 1) sheet.hiddenRows.add(row);
    expect(computePrintLayout(workbook, sheet).pages.map(describePage).slice(0, 2)).toEqual(['r0-75 c0-7', 'r76-99 c0-7']);
  });

  it('gives an oversized column a page of its own and says so', () => {
    const { workbook, sheet } = grid(3, 3);
    sheet.colWidths.set(1, 200);
    const layout = computePrintLayout(workbook, sheet);
    expect(layout.pages.map(describePage)).toEqual(['r0-2 c0-0', 'r0-2 c1-1', 'r0-2 c2-2']);
    expect(layout.warnings.map((warning) => warning.code)).toEqual(['oversizedColumn']);
  });

  it('has no page for an empty sheet and says so, even with whole-column or whole-row print areas', () => {
    const workbook = createEmptyWorkbook();
    const sheet = workbook.sheets[0]!;
    const layout = computePrintLayout(workbook, sheet);
    expect(layout.pageCount).toBe(0);
    expect(layout.warnings.map((warning) => warning.code)).toEqual(['emptySheet']);

    setPrintArea(workbook, sheet, [parseAreaReference('$A:$C')!]);
    setPageSetup(sheet, { fitToPage: true, fitToWidth: 1, fitToHeight: 1 });
    const wholeCols = computePrintLayout(workbook, sheet);
    expect(wholeCols.pageCount).toBe(0);
    expect(wholeCols.warnings.map((warning) => warning.code)).toEqual(['emptySheet']);

    setPrintArea(workbook, sheet, [parseAreaReference('$1:$5')!]);
    const wholeRows = computePrintLayout(workbook, sheet);
    expect(wholeRows.pageCount).toBe(0);
    expect(wholeRows.warnings.map((warning) => warning.code)).toEqual(['emptySheet']);
  });

  it('warns about a paper it does not know', () => {
    const { workbook, sheet } = grid(2, 2);
    setPageSetup(sheet, { paperSize: 118 });
    expect(computePrintLayout(workbook, sheet).warnings.map((warning) => warning.code)).toEqual(['unknownPaper']);
  });

  it('writes the header and footer of each page, numbered from the first page number', () => {
    const { workbook, sheet } = grid(100, 3);
    setPageSetup(sheet, {
      firstPageNumber: 5,
      headerFooter: { oddHeader: '&C&A', oddFooter: '&LPage &P sur &N&R&F', differentFirst: true, firstHeader: '&CCouverture' },
    });
    const layout = computePrintLayout(workbook, sheet, { fileName: 'budget.xlsx', now: NOW });
    expect(layout.pages.map((page) => page.number)).toEqual([5, 6, 7]);
    expect(layout.pages[0]!.header.center).toBe('Couverture');
    expect(layout.pages[1]!.header.center).toBe('Données');
    expect(layout.pages[2]!.footer).toEqual({ left: 'Page 7 sur 3', center: '', right: 'budget.xlsx' });
  });
});
