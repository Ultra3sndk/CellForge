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

/** Computes a compact FNV-1a fingerprint for binary payloads. */
function fingerprintBytes(bytes: Uint8Array): string {
  let hash = 0x811c9dc5;
  for (let index = 0; index < bytes.length; index += 1) {
    hash ^= bytes[index]!;
    hash = Math.imul(hash, 0x01000193);
  }
  return `bytes:${bytes.length}:${(hash >>> 0).toString(16).padStart(8, '0')}`;
}

function replaceBinary(_key: string, value: unknown): unknown {
  return value instanceof Uint8Array ? fingerprintBytes(value) : value;
}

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
    return JSON.stringify(
      [...value].sort(([left], [right]) => String(left).localeCompare(String(right))),
      replaceBinary,
    );
  }
  if (value instanceof Set) return JSON.stringify([...value].sort((left, right) => String(left).localeCompare(String(right))));
  return JSON.stringify(value, replaceBinary);
}

/** Renders a string map with sorted keys so insertion order never creates noise. */
function renderRecord(record: Record<string, string> | undefined): string {
  if (record === undefined) return 'absent';
  return JSON.stringify(Object.entries(record).sort(([left], [right]) => left.localeCompare(right)));
}

/** Renders a map of element lists in deterministic key and item order. */
function renderElementMap(elements: Map<string, string[]>): string {
  return render(
    [...elements]
      .map(([name, parts]) => [name, [...parts].sort()] as const)
      .sort(([left], [right]) => left.localeCompare(right)),
  );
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
          .map(([key, cell]) => [
            key,
            cell.t,
            cell.v ?? null,
            cell.f ?? null,
            cell.F ?? null,
            cell.D ?? null,
            cell.z ?? null,
            cell.l === undefined
              ? null
              : { target: cell.l.target, ...(cell.l.tooltip === undefined ? {} : { tooltip: cell.l.tooltip }) },
            styleKey(resolveStyle(model, cell.s)),
          ])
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
    pageSetup: { value: render(sheet.pageSetup) },
    charts: { value: render(sheet.charts) },
    pivots: { value: render(sheet.pivots) },
    tables: { value: render(sheet.tables) },
    comments: { value: render(sheet.comments) },
    drawings: { value: render(sheet.drawings) },
    conditionalFormats: { value: render(sheet.conditionalFormats) },
    dataValidations: { value: render(sheet.dataValidations) },
    sparklines: { value: render(sheet.sparklines) },
    protection: { value: render(sheet.protection) },
    threadedComments: { value: render(sheet.threadedComments) },
    slicers: { value: render(sheet.slicers) },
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
    preserved: { value: renderElementMap(sheet.preservedElements) },
    preservedSheetNamespaces: { value: renderRecord(sheet.preservedSheetNamespaces) },
    preservedRelationships: { value: render(sheet.preservedRelationships) },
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
    'workbook.themePalette': { value: render(model.themePalette) },
    'workbook.styleElements': { value: renderElementMap(model.styles.preservedElements) },
    'workbook.preservedParts': { value: render(model.preservedParts) },
    'workbook.preservedContentTypes': { value: render(model.preservedContentTypes) },
    'workbook.elements': { value: renderElementMap(model.preservedWorkbookElements) },
    'workbook.preservedWorkbookNamespaces': { value: renderRecord(model.preservedWorkbookNamespaces) },
    'workbook.relationships': {
      value: render((model.preservedWorkbookRelationships ?? []).map((entry) => entry.partName ?? 'external').sort()),
    },
    'workbook.externalLinks': { value: render(model.externalLinks) },
    'workbook.queries': { value: render(model.queries) },
    'workbook.scripts': { value: render(model.scripts) },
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
