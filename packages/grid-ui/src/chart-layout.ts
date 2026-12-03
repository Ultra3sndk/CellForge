/**
 * Chart anchors ↔ pixel boxes on the grid.
 *
 * Excel states anchors in EMU and cell indices; the overlay paints in CSS pixels.
 * Row and column headers are subtracted so a chart pinned to A1 sits on the
 * sheet, not on the header chrome.
 */

import type { ChartAnchorModel, ChartModel, SheetModel } from '@cellforge/model';

import { charactersToPixels, pointsToPixels } from './sizes.js';

/** EMU per CSS pixel at 96 DPI (914400 / 96). */
export const EMU_PER_PIXEL = 9_525;

/** Approximate width of Univer's row header, in pixels. */
export const ROW_HEADER_WIDTH = 46;

/** Approximate height of Univer's column header, in pixels. */
export const COLUMN_HEADER_HEIGHT = 20;

/** Pixel box of a chart on the sheet surface. */
export interface ChartBox {
  left: number;
  top: number;
  width: number;
  height: number;
}

/**
 * Converts EMU to CSS pixels.
 *
 * @param emu Length in English Metric Units.
 * @returns Length in pixels.
 */
export function emuToPixels(emu: number): number {
  return emu / EMU_PER_PIXEL;
}

/**
 * Converts CSS pixels to EMU.
 *
 * @param pixels Length in pixels.
 * @returns Length in English Metric Units.
 */
export function pixelsToEmu(pixels: number): number {
  return Math.round(pixels * EMU_PER_PIXEL);
}

/**
 * Cumulative offset from the sheet origin to the left of a column.
 *
 * @param sheet Worksheet owning the widths.
 * @param col Zero-based column index.
 * @returns Offset in pixels.
 */
export function columnOffset(sheet: SheetModel, col: number): number {
  let offset = 0;
  for (let index = 0; index < col; index += 1) {
    if (sheet.hiddenCols.has(index)) continue;
    offset += charactersToPixels(sheet.colWidths.get(index) ?? sheet.defaultColWidth);
  }
  return offset;
}

/**
 * Cumulative offset from the sheet origin to the top of a row.
 *
 * @param sheet Worksheet owning the heights.
 * @param row Zero-based row index.
 * @returns Offset in pixels.
 */
export function rowOffset(sheet: SheetModel, row: number): number {
  let offset = 0;
  for (let index = 0; index < row; index += 1) {
    if (sheet.hiddenRows.has(index)) continue;
    offset += pointsToPixels(sheet.rowHeights.get(index) ?? sheet.defaultRowHeight);
  }
  return offset;
}

/**
 * Pixel box of a chart, including the row/column header chrome.
 *
 * @param sheet Worksheet the chart sits on.
 * @param chart Chart whose anchor is converted.
 * @returns The box in overlay coordinates.
 */
export function chartBox(sheet: SheetModel, chart: ChartModel): ChartBox {
  const from = chart.anchor.from;
  const left = ROW_HEADER_WIDTH + columnOffset(sheet, from.col) + emuToPixels(from.colOff);
  const top = COLUMN_HEADER_HEIGHT + rowOffset(sheet, from.row) + emuToPixels(from.rowOff);
  if (chart.anchor.kind === 'twoCell' && chart.anchor.to !== undefined) {
    const to = chart.anchor.to;
    const right = ROW_HEADER_WIDTH + columnOffset(sheet, to.col) + emuToPixels(to.colOff);
    const bottom = COLUMN_HEADER_HEIGHT + rowOffset(sheet, to.row) + emuToPixels(to.rowOff);
    return { left, top, width: Math.max(40, right - left), height: Math.max(40, bottom - top) };
  }
  return {
    left,
    top,
    width: Math.max(40, emuToPixels(chart.anchor.ext?.cx ?? 5_400_000)),
    height: Math.max(40, emuToPixels(chart.anchor.ext?.cy ?? 2_743_200)),
  };
}

/**
 * Builds a one-cell anchor from a pixel box.
 *
 * @param sheet Worksheet used to map pixels back to cells.
 * @param box Pixel box in overlay coordinates.
 * @returns An anchor that paints at that box.
 */
export function anchorFromBox(sheet: SheetModel, box: ChartBox): ChartAnchorModel {
  const sheetLeft = Math.max(0, box.left - ROW_HEADER_WIDTH);
  const sheetTop = Math.max(0, box.top - COLUMN_HEADER_HEIGHT);
  const from = cellAtOffset(sheet, sheetLeft, sheetTop);
  return {
    kind: 'oneCell',
    from,
    ext: { cx: pixelsToEmu(box.width), cy: pixelsToEmu(box.height) },
  };
}

/**
 * Finds the cell and EMU offset for a point on the sheet.
 *
 * @param sheet Worksheet.
 * @param x Horizontal offset from the sheet origin, in pixels.
 * @param y Vertical offset from the sheet origin, in pixels.
 * @returns Anchor point.
 */
function cellAtOffset(sheet: SheetModel, x: number, y: number): ChartAnchorModel['from'] {
  let col = 0;
  let remainingX = x;
  for (;;) {
    if (sheet.hiddenCols.has(col)) {
      col += 1;
      continue;
    }
    const width = charactersToPixels(sheet.colWidths.get(col) ?? sheet.defaultColWidth);
    if (remainingX <= width || col >= 1000) {
      const vertical = rowAtOffset(sheet, y);
      return {
        col,
        row: vertical.row,
        colOff: pixelsToEmu(Math.max(0, remainingX)),
        rowOff: vertical.rowOff,
      };
    }
    remainingX -= width;
    col += 1;
  }
}

function rowAtOffset(sheet: SheetModel, y: number): { row: number; rowOff: number } {
  let row = 0;
  let remaining = y;
  for (;;) {
    if (sheet.hiddenRows.has(row)) {
      row += 1;
      continue;
    }
    const height = pointsToPixels(sheet.rowHeights.get(row) ?? sheet.defaultRowHeight);
    if (remaining <= height || row >= 10_000) {
      return { row, rowOff: pixelsToEmu(Math.max(0, remaining)) };
    }
    remaining -= height;
    row += 1;
  }
}
