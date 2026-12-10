/**
 * Interactive pivot table slicers (`SheetModel.slicers`) CRUD and sync helpers.
 *
 * Slicers provide one-click visual filtering over a pivot table's source field.
 * Updating or removing a slicer refreshes the linked pivot table immediately.
 */

import { normalizeRange } from './address.js';
import {
  parsePivotSourceRange,
  pivotFieldNames,
  refreshPivot,
  resolvePivotSourceSheet,
} from './pivots.js';
import type { PivotTableModel, SheetModel, SlicerAnchorModel, SlicerModel, WorkbookModel } from './types.js';

let slicerCounter = 0;

/** Allocates a unique slicer identifier. */
export function nextSlicerId(): string {
  slicerCounter += 1;
  return `slicer-${slicerCounter.toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
}

/** Deep-clones a slicer definition. */
export function cloneSlicer(slicer: SlicerModel): SlicerModel {
  return {
    ...slicer,
    anchor: { ...slicer.anchor },
    ...(slicer.selectedValues === undefined ? {} : { selectedValues: [...slicer.selectedValues] }),
  };
}

/** Finds a pivot table and its owning worksheet by pivot id anywhere in `workbook`. */
export function findPivotById(
  workbook: WorkbookModel,
  pivotId: string,
): { sheet: SheetModel; pivot: PivotTableModel } | undefined {
  for (const sheet of workbook.sheets) {
    for (const pivot of sheet.pivots ?? []) {
      if (pivot.id === pivotId) return { sheet, pivot };
    }
  }
  return undefined;
}

/** Creates a validated slicer targeting a field of an existing pivot table. */
export function createSlicer(
  workbook: WorkbookModel,
  sheet: SheetModel,
  input: {
    pivotId: string;
    field: string;
    name?: string;
    col?: number;
    row?: number;
    widthPx?: number;
    heightPx?: number;
    columns?: number;
    selectedValues?: string[];
  },
): SlicerModel {
  const found = findPivotById(workbook, input.pivotId);
  if (found === undefined) throw new Error(`Unknown pivot table for slicer: ${input.pivotId}`);
  const sourceSheet = resolvePivotSourceSheet(workbook, found.pivot, found.sheet);
  const sourceRange = parsePivotSourceRange(found.pivot.sourceRef);
  if (sourceSheet === undefined || sourceRange === undefined) {
    throw new Error('Cannot resolve pivot source range for slicer');
  }
  const fields = pivotFieldNames(sourceSheet, normalizeRange(sourceRange));
  if (!fields.includes(input.field)) {
    throw new Error(`Unknown slicer field "${input.field}" on pivot "${found.pivot.name}"`);
  }
  const existingCount = sheet.slicers?.length ?? 0;
  const anchor: SlicerAnchorModel = {
    col: Math.max(0, Math.round(input.col ?? 6 + existingCount * 3)),
    row: Math.max(0, Math.round(input.row ?? 1)),
    widthPx: Math.max(140, Math.round(input.widthPx ?? 190)),
    heightPx: Math.max(110, Math.round(input.heightPx ?? 210)),
  };
  return {
    id: nextSlicerId(),
    name: input.name?.trim() || input.field,
    pivotId: input.pivotId,
    field: input.field,
    ...(input.selectedValues !== undefined && input.selectedValues.length > 0
      ? { selectedValues: [...input.selectedValues] }
      : {}),
    anchor,
    ...(input.columns !== undefined && input.columns > 1 ? { columns: Math.min(6, Math.round(input.columns)) } : {}),
  };
}

/** Adds a slicer to `sheet`. */
export function addSlicer(sheet: SheetModel, slicer: SlicerModel): SlicerModel {
  const copy = cloneSlicer(slicer);
  sheet.slicers = [...(sheet.slicers ?? []), copy];
  return copy;
}

/** Updates a slicer's active filter values and refreshes its linked pivot table. */
export function updateSlicerSelection(
  workbook: WorkbookModel,
  sheet: SheetModel,
  slicerId: string,
  selectedValues: string[] | undefined,
): boolean {
  const slicer = (sheet.slicers ?? []).find((entry) => entry.id === slicerId);
  if (slicer === undefined) return false;
  if (selectedValues === undefined || selectedValues.length === 0) {
    delete slicer.selectedValues;
  } else {
    slicer.selectedValues = [...selectedValues];
  }
  const found = findPivotById(workbook, slicer.pivotId);
  if (found !== undefined && found.pivot.editable) {
    refreshPivot(workbook, found.sheet, found.pivot);
  }
  return true;
}

/** Updates a slicer card's position/dimensions on `sheet`. */
export function moveSlicer(sheet: SheetModel, slicerId: string, anchor: Partial<SlicerAnchorModel>): boolean {
  const slicer = (sheet.slicers ?? []).find((entry) => entry.id === slicerId);
  if (slicer === undefined) return false;
  slicer.anchor = {
    col: Math.max(0, Math.round(anchor.col ?? slicer.anchor.col)),
    row: Math.max(0, Math.round(anchor.row ?? slicer.anchor.row)),
    widthPx: Math.max(140, Math.round(anchor.widthPx ?? slicer.anchor.widthPx)),
    heightPx: Math.max(110, Math.round(anchor.heightPx ?? slicer.anchor.heightPx)),
  };
  return true;
}

/** Removes a slicer by id and refreshes its linked pivot table. */
export function removeSlicer(workbook: WorkbookModel, sheet: SheetModel, slicerId: string): boolean {
  const list = sheet.slicers ?? [];
  const target = list.find((entry) => entry.id === slicerId);
  if (target === undefined) return false;
  const next = list.filter((entry) => entry.id !== slicerId);
  sheet.slicers = next.length === 0 ? undefined : next;
  const found = findPivotById(workbook, target.pivotId);
  if (found !== undefined && found.pivot.editable) {
    refreshPivot(workbook, found.sheet, found.pivot);
  }
  return true;
}
