/**
 * Style table interning.
 *
 * Excel stores one format record per distinct combination and lets cells refer
 * to it by index. Interning keeps memory and file size proportional to the
 * number of distinct formats instead of the number of formatted cells, and it
 * makes round-trip comparison of a `.xlsx` file meaningful: equal styles produce
 * equal records.
 */

import type { CellStyleModel, StyleTableModel, WorkbookModel } from './types.js';

/**
 * Creates a style table holding only the default record.
 *
 * Index 0 is always the default format, matching OOXML `cellXfs[0]`.
 *
 * @returns A fresh style table.
 */
export function createStyleTable(): StyleTableModel {
  return { cellXfs: [{}], preservedElements: new Map() };
}

/**
 * Builds the canonical key of a style record.
 *
 * Property order is fixed so that two equal styles always produce the same key,
 * whatever order their fields were assigned in.
 *
 * @param style Style record to key.
 * @returns A stable string key.
 */
export function styleKey(style: CellStyleModel): string {
  return JSON.stringify([
    style.font === undefined
      ? null
      : [
          style.font.name ?? null,
          style.font.size ?? null,
          style.font.bold ?? null,
          style.font.italic ?? null,
          style.font.underline ?? null,
          style.font.strike ?? null,
          style.font.color ?? null,
        ],
    style.fill === undefined
      ? null
      : [style.fill.pattern ?? null, style.fill.fgColor ?? null, style.fill.bgColor ?? null],
    style.border === undefined
      ? null
      : [
          edgeKey(style.border.top),
          edgeKey(style.border.right),
          edgeKey(style.border.bottom),
          edgeKey(style.border.left),
          edgeKey(style.border.diagonal),
          style.border.diagonalUp ?? null,
          style.border.diagonalDown ?? null,
        ],
    style.alignment === undefined
      ? null
      : [
          style.alignment.horizontal ?? null,
          style.alignment.vertical ?? null,
          style.alignment.wrapText ?? null,
          style.alignment.textRotation ?? null,
          style.alignment.indent ?? null,
          style.alignment.shrinkToFit ?? null,
          style.alignment.readingOrder ?? null,
        ],
    style.numFmt ?? null,
  ]);
}

/**
 * Returns an interned index for a style, adding it when it is new.
 *
 * The record is copied before being stored, so later mutation of the caller's
 * object cannot invalidate an index that was already handed out.
 *
 * @param table Style table to intern into.
 * @param style Style to intern.
 * @returns The index of the style in `table.cellXfs`.
 */
export function internStyle(table: StyleTableModel, style: CellStyleModel): number {
  const key = styleKey(style);
  const existing = table.cellXfs.findIndex((candidate) => styleKey(candidate) === key);
  if (existing >= 0) return existing;
  const index = table.cellXfs.length;
  table.cellXfs.push(cloneStyle(style));
  return index;
}

/**
 * Reads a style record by index.
 *
 * @param table Style table to read.
 * @param index Index stored on a cell.
 * @returns The style, or `undefined` when the index is out of range.
 */
export function getStyleAt(table: StyleTableModel, index: number | undefined): CellStyleModel | undefined {
  if (index === undefined || index < 0 || index >= table.cellXfs.length) return undefined;
  return table.cellXfs[index];
}

/**
 * Resolves the effective style of a cell, falling back to the default record.
 *
 * @param workbook Workbook owning the style table.
 * @param styleIndex Index carried by the cell, if any.
 * @returns The style record, never `undefined`.
 */
export function resolveStyle(workbook: WorkbookModel, styleIndex: number | undefined): CellStyleModel {
  return getStyleAt(workbook.styles, styleIndex) ?? workbook.styles.cellXfs[0] ?? {};
}

/**
 * Copies a style record.
 *
 * @param style Style to copy.
 * @returns A structurally independent copy.
 */
export function cloneStyle(style: CellStyleModel): CellStyleModel {
  const copy: CellStyleModel = {};
  if (style.font !== undefined) copy.font = { ...style.font };
  if (style.fill !== undefined) copy.fill = { ...style.fill };
  if (style.border !== undefined) {
    const border: NonNullable<CellStyleModel['border']> = {};
    if (style.border.top !== undefined) border.top = { ...style.border.top };
    if (style.border.right !== undefined) border.right = { ...style.border.right };
    if (style.border.bottom !== undefined) border.bottom = { ...style.border.bottom };
    if (style.border.left !== undefined) border.left = { ...style.border.left };
    if (style.border.diagonal !== undefined) border.diagonal = { ...style.border.diagonal };
    if (style.border.diagonalUp !== undefined) border.diagonalUp = style.border.diagonalUp;
    if (style.border.diagonalDown !== undefined) border.diagonalDown = style.border.diagonalDown;
    copy.border = border;
  }
  if (style.alignment !== undefined) copy.alignment = { ...style.alignment };
  if (style.numFmt !== undefined) copy.numFmt = style.numFmt;
  return copy;
}

/**
 * Keys one border edge.
 *
 * @param edge Border edge, when present.
 * @returns A stable key fragment.
 */
function edgeKey(edge: { style?: string; color?: string } | undefined): string {
  return edge === undefined ? '-' : `${edge.style ?? ''}|${edge.color ?? ''}`;
}
