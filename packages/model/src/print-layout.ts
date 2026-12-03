/**
 * Print preview data: which cells land on which page.
 *
 * Given a sheet's page setup, its print area and the sizes of its rows and
 * columns, this works out the pages a print would produce — their cell ranges,
 * the scale used, the repeated titles and what the headers and footers say — as
 * plain data. The same pages feed an on-screen preview and the PDF export, so
 * the two cannot disagree about where a page ends.
 *
 * Sizes follow the project's conversions: a column of `w` characters is
 * `round(7w + 5)` pixels and a pixel is 3/4 point; a row is stated in points.
 * Excel measures with the printer's metrics, so a page break can fall one
 * row or column away from where Excel puts it. The preview says what *this*
 * application will print, which is what the PDF holds.
 */

import { MAX_COLUMN_INDEX, MAX_ROW_INDEX, normalizeRange, type CellRange } from './address.js';
import {
  getPrintArea,
  getPrintTitles,
  headerFooterFor,
  renderHeaderFooter,
  resolvePaper,
  NORMAL_MARGINS,
  type HeaderFooterSections,
} from './print.js';
import type { PageMarginsModel, PageOrientation, SheetModel, WorkbookModel } from './types.js';
import { getUsedRange } from './workbook.js';

/** Pixels a character of the default font is worth, and the padding Excel adds. */
const CHARACTER_PIXELS = 7;
const PADDING_PIXELS = 5;

/** Points in a pixel at 96 dpi. */
const POINTS_PER_PIXEL = 0.75;

/** Smallest and largest scale Excel accepts. */
const MIN_SCALE = 10;

/** Width of a column in points, hidden or non-positive columns being zero. */
export function columnWidthPoints(sheet: SheetModel, column: number): number {
  if (sheet.hiddenCols.has(column)) return 0;
  const characters = sheet.colWidths.get(column) ?? sheet.defaultColWidth;
  if (!Number.isFinite(characters) || characters <= 0) return 0;
  return Math.max(0, Math.round(characters * CHARACTER_PIXELS + PADDING_PIXELS) * POINTS_PER_PIXEL);
}

/** Height of a row in points, hidden or non-positive rows being zero. */
export function rowHeightPoints(sheet: SheetModel, row: number): number {
  if (sheet.hiddenRows.has(row)) return 0;
  const height = sheet.rowHeights.get(row) ?? sheet.defaultRowHeight;
  if (!Number.isFinite(height) || height <= 0) return 0;
  return height;
}

/** Something a preview can warn about. */
export interface PrintWarning {
  code: 'emptySheet' | 'unknownPaper' | 'oversizedColumn' | 'oversizedRow' | 'fitImpossible';
  message: string;
}

/** One printed page. */
export interface PrintPage {
  /** 0-based position among the sheet's pages. */
  index: number;
  /** Printed number, after `firstPageNumber`. */
  number: number;
  /** Which print area the page belongs to (0 when the whole sheet prints). */
  area: number;
  /** Cells on the page, titles not included. */
  range: CellRange;
  /** Rows repeated above the cells, when this page does not show them itself. */
  titleRows?: { start: number; end: number };
  /** Columns repeated left of the cells, likewise. */
  titleColumns?: { start: number; end: number };
  header: HeaderFooterSections;
  footer: HeaderFooterSections;
}

/** What a print of a sheet looks like. */
export interface PrintLayout {
  sheet: string;
  paper: { name: string; widthPoints: number; heightPoints: number; orientation: PageOrientation; known: boolean };
  /** Margins in inches. */
  margins: PageMarginsModel;
  /** Scale used, in percent; what fitting chose when `fitted`. */
  scale: number;
  /** Whether the scale was chosen to fit a number of pages. */
  fitted: boolean;
  /** The ranges printed: the print area, or the used range. */
  areas: CellRange[];
  pages: PrintPage[];
  pageCount: number;
  printGridlines: boolean;
  printHeadings: boolean;
  centerHorizontally: boolean;
  centerVertically: boolean;
  warnings: PrintWarning[];
}

/** Options of {@link computePrintLayout}. */
export interface PrintLayoutOptions {
  /** Name of the file, for `&F`. */
  fileName?: string;
  /** When it prints, for `&D` and `&T`; the current time by default. */
  now?: Date;
}

/** One cut of an axis: first and last index of a page's share. */
interface Segment {
  first: number;
  last: number;
}

/**
 * Cuts one axis of an area into pages.
 *
 * Fills each page up to what fits, starts a new one at every manual break, and
 * gives a row or column wider than a page a page of its own. Repeated titles take
 * room on every page that does not already show them.
 *
 * @param start First index of the area.
 * @param end Last index of the area.
 * @param size Length of one index, in points of the unscaled sheet.
 * @param available Room on a page, in points of the unscaled sheet.
 * @param breaks Indexes a new page must start at.
 * @param titles Repeated indexes, if any.
 * @param oversized Receives the first index too large to fit, if any.
 * @returns The segments, in order.
 */
function cut(
  start: number,
  end: number,
  size: (index: number) => number,
  available: number,
  breaks: ReadonlySet<number>,
  titles: { start: number; end: number } | undefined,
  oversized: number[],
): Segment[] {
  let titleLength = 0;
  if (titles !== undefined) for (let index = titles.start; index <= titles.end; index += 1) titleLength += size(index);

  const segments: Segment[] = [];
  let position = start;
  while (position <= end) {
    // A title is drawn above the pages that come after it.
    const reserved = titles !== undefined && position > titles.end ? titleLength : 0;
    let used = reserved + size(position);
    let last = position;
    if (used > available) oversized.push(position);
    while (last + 1 <= end && !breaks.has(last + 1) && used + size(last + 1) <= available) {
      last += 1;
      used += size(last);
    }
    segments.push({ first: position, last });
    position = last + 1;
  }
  return segments;
}

/**
 * Clamps a print area to the cells that hold something, and drops unbounded
 * whole-row / whole-column areas when the sheet has no used cells at all.
 *
 * Whole-row and whole-column areas run to the edge of the sheet; printing
 * 1,048,576 rows or 16,384 columns of nothing would stall layout and export.
 *
 * @param area Area as the file states it.
 * @param used Used range of the sheet, or `undefined` on an empty sheet.
 * @returns The bounded area, or `undefined` when nothing in it can be printed.
 */
function resolvePrintArea(area: CellRange, used: CellRange | undefined): CellRange | undefined {
  const normalized = normalizeRange(area);
  const spansMaxRows = normalized.end.row === MAX_ROW_INDEX;
  const spansMaxCols = normalized.end.col === MAX_COLUMN_INDEX;
  if (used === undefined) {
    if (spansMaxRows || spansMaxCols) return undefined;
    return normalized;
  }
  const endRow = spansMaxRows ? used.end.row : normalized.end.row;
  const endCol = spansMaxCols ? used.end.col : normalized.end.col;
  if (endRow < normalized.start.row || endCol < normalized.start.col) return undefined;
  return {
    start: {
      row: normalized.start.row,
      col: normalized.start.col,
    },
    end: {
      row: endRow,
      col: endCol,
    },
  };
}

/**
 * Works out the pages a sheet prints on.
 *
 * @param workbook Workbook owning the sheet and its defined names.
 * @param sheet Worksheet to lay out.
 * @param options File name and time for the headers and footers.
 * @returns The layout; `pageCount` is 0 for a sheet with nothing to print.
 */
export function computePrintLayout(workbook: WorkbookModel, sheet: SheetModel, options: PrintLayoutOptions = {}): PrintLayout {
  const setup = sheet.pageSetup;
  const paper = resolvePaper(setup);
  const margins = { ...NORMAL_MARGINS, ...(setup?.margins ?? {}) };
  const warnings: PrintWarning[] = [];
  if (!paper.known) {
    warnings.push({ code: 'unknownPaper', message: `Paper size ${setup?.paperSize ?? '?'} is not known here; A4 is used.` });
  }

  const used = getUsedRange(sheet);
  const printArea = getPrintArea(workbook, sheet);
  const areas: CellRange[] =
    printArea !== undefined
      ? printArea
          .map((area) => resolvePrintArea(area, used))
          .filter((area): area is CellRange => area !== undefined)
      : used !== undefined
        ? [used]
        : [];
  if (areas.length === 0) warnings.push({ code: 'emptySheet', message: 'There is nothing to print.' });

  const titles = getPrintTitles(workbook, sheet);
  const printableWidth = Math.max(1, paper.widthPoints - (margins.left + margins.right) * 72);
  const printableHeight = Math.max(1, paper.heightPoints - (margins.top + margins.bottom) * 72);
  const rowBreaks = new Set(setup?.rowBreaks ?? []);
  const colBreaks = new Set(setup?.colBreaks ?? []);
  const noBreaks: ReadonlySet<number> = new Set();

  const widthOf = (column: number): number => columnWidthPoints(sheet, column);
  const heightOf = (row: number): number => rowHeightPoints(sheet, row);

  const across = (area: CellRange, scale: number, breaks: ReadonlySet<number>, oversized: number[]): Segment[] =>
    cut(area.start.col, area.end.col, widthOf, printableWidth / (scale / 100), breaks, titles?.columns, oversized);
  const down = (area: CellRange, scale: number, breaks: ReadonlySet<number>, oversized: number[]): Segment[] =>
    cut(area.start.row, area.end.row, heightOf, printableHeight / (scale / 100), breaks, titles?.rows, oversized);

  // The scale: stated, or the largest that fits the requested number of pages.
  let scale = setup?.scale ?? 100;
  let fitted = false;
  if (setup?.fitToPage === true && areas.length > 0) {
    fitted = true;
    const wide = setup.fitToWidth ?? 1;
    const tall = setup.fitToHeight ?? 1;
    const fits = (candidate: number): boolean =>
      areas.every(
        (area) =>
          (wide === 0 || across(area, candidate, noBreaks, []).length <= wide) &&
          (tall === 0 || down(area, candidate, noBreaks, []).length <= tall),
      );
    if (fits(100)) {
      scale = 100;
    } else if (!fits(MIN_SCALE)) {
      scale = MIN_SCALE;
      warnings.push({ code: 'fitImpossible', message: `The sheet does not fit ${wide || 'any number of'} by ${tall || 'any number of'} pages even at ${MIN_SCALE}%.` });
    } else {
      let low = MIN_SCALE;
      let high = 100;
      while (high - low > 1) {
        const middle = Math.floor((low + high) / 2);
        if (fits(middle)) low = middle;
        else high = middle;
      }
      scale = low;
    }
  }

  const useBreaks = !fitted;
  const oversizedColumns: number[] = [];
  const oversizedRows: number[] = [];
  const pages: PrintPage[] = [];
  const raw: { area: number; range: CellRange; titleRows?: { start: number; end: number }; titleColumns?: { start: number; end: number } }[] = [];

  areas.forEach((area, areaIndex) => {
    const columns = across(area, scale, useBreaks ? colBreaks : noBreaks, oversizedColumns);
    const rows = down(area, scale, useBreaks ? rowBreaks : noBreaks, oversizedRows);
    const order = setup?.pageOrder === 'overThenDown' ? 'rows-first' : 'columns-first';
    const push = (column: Segment, row: Segment): void => {
      const page: (typeof raw)[number] = {
        area: areaIndex,
        range: { start: { row: row.first, col: column.first }, end: { row: row.last, col: column.last } },
      };
      if (titles?.rows !== undefined && row.first > titles.rows.end) page.titleRows = { ...titles.rows };
      if (titles?.columns !== undefined && column.first > titles.columns.end) page.titleColumns = { ...titles.columns };
      raw.push(page);
    };
    // "Down, then over" fills a column of pages before the next.
    if (order === 'columns-first') for (const column of columns) for (const row of rows) push(column, row);
    else for (const row of rows) for (const column of columns) push(column, row);
  });

  if (oversizedColumns.length > 0) {
    warnings.push({ code: 'oversizedColumn', message: `A column is wider than a page (first: column index ${oversizedColumns[0]}); it prints on a page of its own, cut at the margin.` });
  }
  if (oversizedRows.length > 0) {
    warnings.push({ code: 'oversizedRow', message: `A row is taller than a page (first: row index ${oversizedRows[0]}); it prints on a page of its own, cut at the margin.` });
  }

  const first = setup?.firstPageNumber ?? 1;
  const now = options.now ?? new Date();
  raw.forEach((entry, index) => {
    const number = first + index;
    const texts = headerFooterFor(setup?.headerFooter, index, number);
    const context = { page: number, pages: raw.length, sheetName: sheet.name, fileName: options.fileName ?? '', now };
    pages.push({
      index,
      number,
      ...entry,
      header: renderHeaderFooter(texts.header, context),
      footer: renderHeaderFooter(texts.footer, context),
    });
  });

  return {
    sheet: sheet.name,
    paper: { name: paper.name, widthPoints: paper.widthPoints, heightPoints: paper.heightPoints, orientation: paper.orientation, known: paper.known },
    margins,
    scale,
    fitted,
    areas,
    pages,
    pageCount: pages.length,
    printGridlines: setup?.printGridlines === true,
    printHeadings: setup?.printHeadings === true,
    centerHorizontally: setup?.centerHorizontally === true,
    centerVertically: setup?.centerVertically === true,
    warnings,
  };
}
