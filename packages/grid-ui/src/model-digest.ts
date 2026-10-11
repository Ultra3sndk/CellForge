/**
 * Comparing two documents across the grid.
 *
 * The smoke checks mount a document in the real grid, read it back, and have to
 * say whether the document survived. Naming the field that moved is the whole
 * point — "something moved" is not a diagnosis — so a digest is one entry per
 * fact, keyed by where the fact lives.
 *
 * Two things are deliberately not compared at all, and one is compared with a
 * tolerance:
 *
 * - Identifiers, because a reader hands out fresh ones.
 * - A cell's style *index*, because the style table is rebuilt on every read; the
 *   style a cell resolves to is compared instead, which is what a reader sees.
 * - Row heights and column widths, because the grid states them in whole pixels
 *   while the format states them in points and characters. They are compared
 *   within `SIZE_ROUNDING_*`, which is half a pixel expressed in the model's own
 *   unit — and that bound is itself checked against the conversions rather than
 *   asserted. Dropping sizes from the comparison would be simpler and would hide
 *   exactly the loss this file exists to find: a row height the grid forgets.
 */

import { resolveStyle, styleKey, type SheetModel, type WorkbookModel } from '@cellforge/model';

import { withinRounding, type SizeUnit } from './sizes.js';

export type { SizeUnit } from './sizes.js';

/** One comparable fact about a document. */
export interface DigestEntry {
  /** Comparable form: two entries agree when this text is the same. */
  readonly value: string;
  /** Unit, when the value is a size that went through the grid's pixels. */
  readonly unit?: SizeUnit;
}

/** One entry per fact, keyed by where the fact lives. */
export type Digest = Record<string, DigestEntry>;

/**
 * Renders a value in a form two of them can be compared in.
 *
 * Maps and sets are sorted, because a collection that came back whole was rebuilt
 * and its order says nothing.
 *
 * @param value Value to render.
 * @returns Its comparable form.
 */
function render(value: unknown): string {
  if (value === undefined) return 'absent';
  if (value instanceof Map) {
    return JSON.stringify([...value].sort(([left], [right]) => String(left).localeCompare(String(right))));
  }
  if (value instanceof Set) return JSON.stringify([...value].sort((left, right) => String(left).localeCompare(String(right))));
  return JSON.stringify(value);
}

/**
 * Reduces a sheet to the facts a save has to keep.
 *
 * @param model Workbook the sheet belongs to.
 * @param sheet Sheet to digest.
 * @returns One entry per fact, keyed by field name.
 */
export function digestSheet(model: WorkbookModel, sheet: SheetModel): Digest {
  const digest: Digest = {
    name: { value: sheet.name },
    visibility: { value: sheet.visibility },
    cells: {
      value: JSON.stringify(
        [...sheet.cells]
          .map(([key, cell]) => [key, cell.t, cell.v ?? null, cell.f ?? null, styleKey(resolveStyle(model, cell.s))])
          .sort(),
      ),
    },
    merges: { value: render(sheet.merges.map((merge) => JSON.stringify(merge)).sort()) },
    panes: { value: render(sheet.panes) },
    splitPanes: { value: render(sheet.splitPanes) },
    hiddenCols: { value: render(sheet.hiddenCols) },
    hiddenRows: { value: render(sheet.hiddenRows) },
    defaultColWidth: { value: String(sheet.defaultColWidth), unit: 'characters' },
    defaultRowHeight: { value: String(sheet.defaultRowHeight), unit: 'points' },
    rowLevels: { value: render(sheet.rowLevels) },
    colLevels: { value: render(sheet.colLevels) },
    autoFilter: { value: render(sheet.autoFilter) },
    tabColor: { value: render(sheet.tabColor) },
    viewAttributes: { value: render(sheet.preservedViewAttributes) },
    selections: { value: render(sheet.selections) },
    view: {
      value: render([
        sheet.showGridLines,
        sheet.zoomScale,
        sheet.rightToLeft,
        sheet.showZeros,
        sheet.showFormulas,
        sheet.showRowColHeaders,
        sheet.viewMode,
        sheet.zoomScaleNormal,
        sheet.zeroHeight,
        sheet.baseColWidth,
        sheet.customHeight,
        sheet.thickTop,
        sheet.thickBottom,
      ]),
    },
    preserved: { value: render([...sheet.preservedElements].map(([name, parts]) => [name, [...parts].sort()])) },
  };
  // One entry per sized row and column rather than a single rendered map: a field
  // names the row, so a loss is reported as "Feuille.rowHeight.5" rather than as a
  // wall of numbers, and each size carries the unit its rounding is measured in.
  for (const [index, points] of sheet.rowHeights) {
    digest[`rowHeight.${String(index)}`] = { value: String(points), unit: 'points' };
  }
  for (const [index, characters] of sheet.colWidths) {
    digest[`colWidth.${String(index)}`] = { value: String(characters), unit: 'characters' };
  }
  return digest;
}

/**
 * Reduces a workbook to the facts a save has to keep.
 *
 * @param model Workbook to digest.
 * @returns One entry per fact, keyed by where it lives.
 */
export function digestOf(model: WorkbookModel): Digest {
  const digest: Digest = {
    'workbook.dateSystem': { value: model.dateSystem },
    'workbook.activeSheet': { value: String(model.activeSheet) },
    'workbook.definedNames': { value: render(model.definedNames) },
    'workbook.props': { value: render(model.props) },
    'workbook.preservedParts': { value: render([...model.preservedParts.keys()].sort()) },
    'workbook.elements': {
      value: render([...model.preservedWorkbookElements].map(([name, parts]) => [name, [...parts].sort()])),
    },
    'workbook.relationships': {
      value: render((model.preservedWorkbookRelationships ?? []).map((entry) => entry.partName ?? 'external').sort()),
    },
    'workbook.sheetNames': { value: render(model.sheets.map((sheet) => sheet.name)) },
  };
  model.sheets.forEach((sheet) => {
    for (const [field, entry] of Object.entries(digestSheet(model, sheet))) {
      digest[`${sheet.name}.${field}`] = entry;
    }
  });
  return digest;
}

/**
 * Lists the entries whose digest moved.
 *
 * @param before Digest of the model that went in.
 * @param after Digest of the model that came back.
 * @returns One line per entry that moved, with both sides.
 */
export function differences(before: Digest, after: Digest): string[] {
  // Both sides, so that an entry the grid dropped entirely is reported instead of
  // being invisible for only existing in one of the two.
  const fields = [...new Set([...Object.keys(before), ...Object.keys(after)])].sort();
  return fields.flatMap((field) => {
    const left = before[field];
    const right = after[field];
    if (left !== undefined && right !== undefined) {
      if (left.value === right.value) return [];
      const unit = left.unit ?? right.unit;
      if (unit !== undefined && withinRounding(Number(left.value), Number(right.value), unit)) return [];
    }
    return [`${field}: ${short(left?.value)} → ${short(right?.value)}`];
  });
}

/**
 * Trims a digest value for a failure message.
 *
 * @param value Value to trim.
 * @returns Its first eighty characters.
 */
export function short(value: string | undefined): string {
  const text = value ?? 'absent';
  return text.length <= 80 ? text : `${text.slice(0, 80)}…`;
}
