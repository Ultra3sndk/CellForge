/**
 * In-cell sparklines (`SparklineModel`): creation, cloning, CRUD, and series resolution.
 *
 * Pure domain module (zero DOM / Node imports) shared by the grid overlay,
 * PDF vector writer, OOXML x14:sparklineGroups layer, and tests.
 */

import { forEachCellInRange, parseCellKey, parseRange, toCellKey, type CellKey } from './address.js';
import { normalizeRgbHex } from './rules.js';
import type { SheetModel, SparklineModel, SparklineType, WorkbookModel } from './types.js';
import { cellNumericValue } from './values.js';
import { sheetByName } from './workbook.js';

let sparklineCounter = 0;

/** Allocates a unique sparkline identifier. */
export function nextSparklineId(): string {
  sparklineCounter += 1;
  return `spk-${sparklineCounter.toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
}

/** Deep-clones a sparkline model. */
export function cloneSparkline(sparkline: SparklineModel): SparklineModel {
  return { ...sparkline };
}

/** Input options for creating a sparkline. */
export interface CreateSparklineInput {
  cell: CellKey;
  dataRange: string;
  type: SparklineType;
  color?: string;
  negativeColor?: string;
  highPointColor?: string;
  lowPointColor?: string;
  showMarkers?: boolean;
}

/** Validates and constructs a normalized {@link SparklineModel}. */
export function createSparkline(input: CreateSparklineInput): SparklineModel {
  const ref = parseCellKey(input.cell.trim().replace(/\$/g, ''));
  if (ref === undefined) throw new Error(`Invalid sparkline cell: ${input.cell}`);
  const dataRange = input.dataRange.trim().replace(/^=/, '');
  if (dataRange === '') throw new Error('Sparkline data range cannot be empty');

  const color = normalizeRgbHex(input.color);
  const negativeColor = normalizeRgbHex(input.negativeColor);
  const highPointColor = normalizeRgbHex(input.highPointColor);
  const lowPointColor = normalizeRgbHex(input.lowPointColor);

  return {
    id: nextSparklineId(),
    cell: toCellKey(ref),
    dataRange,
    type: input.type,
    ...(color === undefined ? {} : { color }),
    ...(negativeColor === undefined ? {} : { negativeColor }),
    ...(highPointColor === undefined ? {} : { highPointColor }),
    ...(lowPointColor === undefined ? {} : { lowPointColor }),
    ...(input.showMarkers === true ? { showMarkers: true } : {}),
  };
}

/** Adds or replaces a sparkline at the same destination cell on `sheet`. */
export function addSparkline(sheet: SheetModel, sparkline: SparklineModel): void {
  const list = (sheet.sparklines ?? []).filter((entry) => entry.cell !== sparkline.cell);
  list.push(cloneSparkline(sparkline));
  sheet.sparklines = list;
}

/** Removes a sparkline by id or destination cell key. */
export function removeSparkline(sheet: SheetModel, idOrCell: string): boolean {
  if (sheet.sparklines === undefined) return false;
  const upper = idOrCell.toUpperCase();
  const next = sheet.sparklines.filter((entry) => entry.id !== idOrCell && entry.cell.toUpperCase() !== upper);
  if (next.length === sheet.sparklines.length) return false;
  sheet.sparklines = next.length === 0 ? undefined : next;
  return true;
}

/** Resolves the numeric series values (or `null` for blanks/non-numbers) referenced by `sparkline`. */
export function resolveSparklineValues(
  workbook: WorkbookModel,
  sheet: SheetModel,
  sparkline: SparklineModel,
): (number | null)[] {
  const raw = sparkline.dataRange.trim().replace(/^=/, '');
  const bang = raw.lastIndexOf('!');
  let targetSheet: SheetModel | undefined = sheet;
  let rangeText = raw;
  if (bang >= 0) {
    const rawName = raw.slice(0, bang).trim();
    const unquoted =
      rawName.startsWith("'") && rawName.endsWith("'")
        ? rawName.slice(1, -1).replace(/''/g, "'")
        : rawName;
    targetSheet = sheetByName(workbook, unquoted);
    rangeText = raw.slice(bang + 1).trim();
  }
  if (targetSheet === undefined) return [];
  const parsed = parseRange(rangeText.replace(/\$/g, ''));
  if (parsed === undefined) {
    const single = parseCellKey(rangeText.replace(/\$/g, ''));
    if (single === undefined) return [];
    const cell = targetSheet.cells.get(toCellKey(single));
    const num = cell === undefined ? undefined : cellNumericValue(cell);
    return [num !== undefined && Number.isFinite(num) ? num : null];
  }
  const values: (number | null)[] = [];
  forEachCellInRange(parsed, (ref) => {
    const cell = targetSheet!.cells.get(toCellKey(ref));
    const num = cell === undefined ? undefined : cellNumericValue(cell);
    values.push(num !== undefined && Number.isFinite(num) ? num : null);
  });
  return values;
}
