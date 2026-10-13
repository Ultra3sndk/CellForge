/**
 * Pivot-table helpers that do not depend on OOXML.
 *
 * Creating a pivot from a range, refreshing its layout into cells, and cloning
 * one live here so the grid and the file layer share one definition.
 */

import {
  columnIndexToName,
  normalizeRange,
  parseCellKey,
  parseRange,
  quoteSheetName,
  toCellKey,
  type CellRange,
  type CellRef,
} from './address.js';
import type {
  PivotAggregation,
  PivotDataFieldModel,
  PivotTableModel,
  SheetModel,
  WorkbookModel,
} from './types.js';
import { toCellModel } from './values.js';

let pivotIdCounter = 0;
let pivotCacheIdCounter = 0;

/**
 * Allocates a pivot identifier unique for this process.
 *
 * @returns A fresh id.
 */
export function nextPivotId(): string {
  pivotIdCounter += 1;
  return `pivot-${pivotIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Allocates a cache identifier not yet used in the workbook.
 *
 * @param workbook Workbook that already holds pivots.
 * @returns A positive cache id.
 */
export function nextPivotCacheId(workbook: WorkbookModel): number {
  let max = pivotCacheIdCounter;
  for (const sheet of workbook.sheets) {
    for (const pivot of sheet.pivots ?? []) {
      max = Math.max(max, pivot.cacheId);
    }
  }
  pivotCacheIdCounter = max + 1;
  return pivotCacheIdCounter;
}

/**
 * Copies a pivot so later edits cannot reach the original.
 *
 * @param pivot Pivot to copy.
 * @returns A structurally independent copy.
 */
export function clonePivot(pivot: PivotTableModel): PivotTableModel {
  return {
    ...pivot,
    rowFields: [...pivot.rowFields],
    colFields: [...pivot.colFields],
    pageFields: [...pivot.pageFields],
    dataFields: pivot.dataFields.map((field) => ({ ...field })),
  };
}

/**
 * Reads the header row of a source range as field names.
 *
 * @param sheet Worksheet that owns the source cells.
 * @param range Source range including the header row.
 * @returns Field names left to right.
 */
export function pivotFieldNames(sheet: SheetModel, range: CellRange): string[] {
  const normalized = normalizeRange(range);
  const names: string[] = [];
  for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
    const cell = sheet.cells.get(toCellKey({ row: normalized.start.row, col }));
    const raw =
      cell === undefined
        ? ''
        : cell.t === 's' && typeof cell.v === 'string'
          ? cell.v
          : cell.w !== undefined
            ? cell.w
            : cell.v === undefined
              ? ''
              : String(cell.v);
    names.push(raw.trim() === '' ? `Field${col - normalized.start.col + 1}` : raw.trim());
  }
  return names;
}

/**
 * Builds a pivot table ready to insert on a sheet.
 *
 * @param workbook Workbook that owns the cache id space.
 * @param sheet Worksheet that will own the pivot layout.
 * @param options Source range, field roles, and optional name / location.
 * @returns The new pivot model (layout cells are filled by {@link refreshPivot}).
 */
export function createPivotTable(
  workbook: WorkbookModel,
  sheet: SheetModel,
  options: {
    sourceRange: CellRange | string;
    rowFields?: string[];
    colFields?: string[];
    pageFields?: string[];
    dataFields?: Array<string | PivotDataFieldModel>;
    name?: string;
    location?: string;
    aggregation?: PivotAggregation;
  },
): PivotTableModel {
  const range =
    typeof options.sourceRange === 'string'
      ? parseRange(options.sourceRange)
      : normalizeRange(options.sourceRange);
  if (range === undefined) throw new Error('A pivot table needs a source range');
  const normalized = normalizeRange(range);
  if (normalized.end.row <= normalized.start.row) {
    throw new Error('A pivot table needs a header row and at least one data row');
  }
  const fields = pivotFieldNames(sheet, normalized);
  const fieldSet = new Set(fields);
  const ensureField = (name: string): void => {
    if (!fieldSet.has(name)) throw new Error(`Unknown pivot field: ${name}`);
  };

  const rowFields = options.rowFields ?? (fields[0] === undefined ? [] : [fields[0]]);
  const colFields = options.colFields ?? [];
  const pageFields = options.pageFields ?? [];
  for (const name of [...rowFields, ...colFields, ...pageFields]) ensureField(name);

  let dataFields: PivotDataFieldModel[];
  if (options.dataFields !== undefined && options.dataFields.length > 0) {
    dataFields = options.dataFields.map((entry) => {
      if (typeof entry === 'string') {
        ensureField(entry);
        return { name: entry, aggregation: options.aggregation ?? 'sum' };
      }
      ensureField(entry.name);
      return { ...entry };
    });
  } else {
    const numeric = fields.find((name) => !rowFields.includes(name) && !colFields.includes(name) && !pageFields.includes(name));
    if (numeric === undefined) throw new Error('A pivot table needs at least one data field');
    dataFields = [{ name: numeric, aggregation: options.aggregation ?? 'sum' }];
  }

  const existing = new Set((sheet.pivots ?? []).map((pivot) => pivot.name));
  let name = options.name ?? 'PivotTable1';
  if (existing.has(name)) {
    let suffix = 2;
    while (existing.has(`PivotTable${suffix}`)) suffix += 1;
    name = `PivotTable${suffix}`;
  }

  const location =
    options.location ??
    `${columnIndexToName(normalized.end.col + 2)}${normalized.start.row + 1}`;

  return {
    id: nextPivotId(),
    name,
    cacheId: nextPivotCacheId(workbook),
    sourceRef: `${quoteSheetName(sheet.name)}!${formatAbsoluteRange(normalized)}`,
    location,
    rowFields,
    colFields,
    pageFields,
    dataFields,
    editable: true,
  };
}

/**
 * Adds a pivot to a worksheet.
 *
 * @param sheet Worksheet to edit.
 * @param pivot Pivot to append.
 */
export function addPivot(sheet: SheetModel, pivot: PivotTableModel): void {
  if (sheet.pivots === undefined) sheet.pivots = [];
  sheet.pivots.push(pivot);
}

/**
 * Replaces a pivot on a worksheet by id.
 *
 * @param sheet Worksheet to edit.
 * @param pivot Pivot that replaces the previous one with the same id.
 * @returns `true` when a pivot was replaced.
 */
export function updatePivot(sheet: SheetModel, pivot: PivotTableModel): boolean {
  if (sheet.pivots === undefined) return false;
  const index = sheet.pivots.findIndex((entry) => entry.id === pivot.id);
  if (index < 0) return false;
  sheet.pivots[index] = pivot;
  return true;
}

/**
 * Removes a pivot by id.
 *
 * @param sheet Worksheet to edit.
 * @param pivotId Identity of the pivot to drop.
 * @returns `true` when a pivot was removed.
 */
export function removePivot(sheet: SheetModel, pivotId: string): boolean {
  if (sheet.pivots === undefined) return false;
  const next = sheet.pivots.filter((entry) => entry.id !== pivotId);
  if (next.length === sheet.pivots.length) return false;
  sheet.pivots = next.length === 0 ? undefined : next;
  return true;
}

/**
 * Resolves the worksheet that holds a pivot's source cells.
 *
 * @param workbook Workbook owning the sheets.
 * @param pivot Pivot whose `sourceRef` may be sheet-qualified.
 * @param fallback Sheet that owns the pivot layout.
 * @returns The source sheet, or `undefined` when the name is unknown.
 */
export function resolvePivotSourceSheet(
  workbook: WorkbookModel,
  pivot: PivotTableModel,
  fallback: SheetModel,
): SheetModel | undefined {
  const bang = pivot.sourceRef.lastIndexOf('!');
  if (bang < 0) return fallback;
  const raw = pivot.sourceRef.slice(0, bang);
  const name = raw.startsWith("'") && raw.endsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw;
  return workbook.sheets.find((sheet) => sheet.name === name) ?? fallback;
}

/**
 * Parses the A1 range of a pivot source, dropping any sheet qualifier.
 *
 * @param sourceRef Source reference.
 * @returns The range, or `undefined` when it is not A1.
 */
export function parsePivotSourceRange(sourceRef: string): CellRange | undefined {
  const bang = sourceRef.lastIndexOf('!');
  const a1 = bang < 0 ? sourceRef : sourceRef.slice(bang + 1);
  return parseRange(a1);
}

/**
 * Aggregates numbers the way Excel's pivot data fields do for the supported set.
 *
 * @param values Collected numbers (and non-numbers for `count`).
 * @param aggregation Aggregation kind.
 * @returns The aggregate, or `undefined` when there is nothing to show.
 */
export function aggregatePivotValues(
  values: readonly (number | string | boolean | null | undefined)[],
  aggregation: PivotAggregation,
): number | undefined {
  if (aggregation === 'count') return values.length;
  const numbers = values.filter((value): value is number => typeof value === 'number' && Number.isFinite(value));
  if (aggregation === 'countNums') return numbers.length;
  if (numbers.length === 0) return undefined;
  switch (aggregation) {
    case 'sum':
      return numbers.reduce((sum, value) => sum + value, 0);
    case 'average':
      return numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
    case 'max':
      return Math.max(...numbers);
    case 'min':
      return Math.min(...numbers);
    case 'product':
      return numbers.reduce((product, value) => product * value, 1);
    case 'stdDev':
      return sampleStdDev(numbers);
    case 'stdDevp':
      return populationStdDev(numbers);
    case 'var':
      return sampleVariance(numbers);
    case 'varp':
      return populationVariance(numbers);
    default:
      return undefined;
  }
}

/**
 * Refreshes a pivot's layout cells from its source data.
 *
 * Page (filter) fields restrict which source rows contribute. The layout is a
 * simple cross-tabulation: row labels down the left, column labels across the
 * top, one block of value columns per data field. Grand totals close each axis.
 *
 * @param workbook Workbook owning the source sheet.
 * @param sheet Worksheet that holds the pivot layout.
 * @param pivot Pivot to refresh; must be editable.
 * @returns The range written, or `undefined` when the pivot cannot be refreshed.
 */
export function refreshPivot(
  workbook: WorkbookModel,
  sheet: SheetModel,
  pivot: PivotTableModel,
): CellRange | undefined {
  if (!pivot.editable) return undefined;
  const sourceSheet = resolvePivotSourceSheet(workbook, pivot, sheet);
  const sourceRange = parsePivotSourceRange(pivot.sourceRef);
  if (sourceSheet === undefined || sourceRange === undefined) return undefined;
  const normalized = normalizeRange(sourceRange);
  const headers = pivotFieldNames(sourceSheet, normalized);
  const indexOf = (name: string): number => {
    const index = headers.indexOf(name);
    if (index < 0) throw new Error(`Unknown pivot field: ${name}`);
    return index;
  };

  type Row = (string | number | boolean | null)[];
  const rows: Row[] = [];
  for (let row = normalized.start.row + 1; row <= normalized.end.row; row += 1) {
    const values: Row = [];
    for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
      const cell = sourceSheet.cells.get(toCellKey({ row, col }));
      if (cell === undefined || cell.v === undefined || cell.t === 'z') values.push(null);
      else if (cell.t === 'n' || cell.t === 'd') values.push(typeof cell.v === 'number' ? cell.v : Number(cell.v));
      else if (cell.t === 'b') values.push(Boolean(cell.v));
      else values.push(String(cell.v));
    }
    rows.push(values);
  }

  const pageIndexes = pivot.pageFields.map(indexOf);
  // Filters: when a page field is present, keep every row (no selected item yet).
  // A later UI will set selected items; for now the field is declared for OOXML.
  void pageIndexes;

  const rowIndexes = pivot.rowFields.map(indexOf);
  const colIndexes = pivot.colFields.map(indexOf);
  const dataSpecs = pivot.dataFields.map((field) => ({
    index: indexOf(field.name),
    aggregation: field.aggregation,
    caption: field.caption ?? defaultDataCaption(field),
  }));

  const rowKeys = new Map<string, string[]>();
  const colKeys = new Map<string, string[]>();
  const buckets = new Map<string, (number | string | boolean | null | undefined)[][]>();

  for (const row of rows) {
    const rowLabels = rowIndexes.map((index) => labelOf(row[index]));
    const colLabels = colIndexes.map((index) => labelOf(row[index]));
    const rowKey = rowLabels.join('\u0001');
    const colKey = colLabels.join('\u0001');
    rowKeys.set(rowKey, rowLabels);
    colKeys.set(colKey, colLabels);
    const key = `${rowKey}\u0002${colKey}`;
    let bucket = buckets.get(key);
    if (bucket === undefined) {
      bucket = dataSpecs.map(() => []);
      buckets.set(key, bucket);
    }
    dataSpecs.forEach((spec, dataIndex) => {
      bucket![dataIndex]!.push(row[spec.index]);
    });
  }

  const sortedRows = [...rowKeys.entries()].sort((left, right) => left[0].localeCompare(right[0]));
  const sortedCols = [...colKeys.entries()].sort((left, right) => left[0].localeCompare(right[0]));
  if (sortedCols.length === 0) sortedCols.push(['', []]);

  const origin = parseCellKey(pivot.location.includes('!') ? pivot.location.slice(pivot.location.lastIndexOf('!') + 1) : pivot.location);
  if (origin === undefined) return undefined;

  const rowFieldCount = Math.max(pivot.rowFields.length, 1);
  const colFieldCount = pivot.colFields.length;
  const dataCount = dataSpecs.length;
  const headerRows = Math.max(colFieldCount, 1) + (dataCount > 1 ? 1 : 0);
  const startRow = origin.row;
  const startCol = origin.col;

  // Clear a generous previous layout footprint before writing.
  const clearRows = Math.max(sortedRows.length + headerRows + 2, 8);
  const clearCols = Math.max(rowFieldCount + sortedCols.length * dataCount + 2, 8);
  for (let row = startRow; row < startRow + clearRows; row += 1) {
    for (let col = startCol; col < startCol + clearCols; col += 1) {
      sheet.cells.delete(toCellKey({ row, col }));
    }
  }

  const write = (row: number, col: number, value: unknown): void => {
    const cell = toCellModel(value);
    if (cell === undefined) sheet.cells.delete(toCellKey({ row, col }));
    else sheet.cells.set(toCellKey({ row, col }), cell);
  };

  // Corner / row field headers.
  pivot.rowFields.forEach((name, index) => {
    write(startRow + headerRows - 1, startCol + index, name);
  });
  if (pivot.rowFields.length === 0) {
    write(startRow + headerRows - 1, startCol, '');
  }

  // Column headers.
  sortedCols.forEach(([, labels], colIndex) => {
    const baseCol = startCol + rowFieldCount + colIndex * dataCount;
    if (colFieldCount === 0) {
      dataSpecs.forEach((spec, dataIndex) => {
        write(startRow, baseCol + dataIndex, spec.caption);
      });
    } else {
      labels.forEach((label, level) => {
        write(startRow + level, baseCol, label);
      });
      if (dataCount > 1) {
        dataSpecs.forEach((spec, dataIndex) => {
          write(startRow + colFieldCount, baseCol + dataIndex, spec.caption);
        });
      }
    }
  });

  // Body.
  sortedRows.forEach(([rowKey, labels], rowIndex) => {
    const bodyRow = startRow + headerRows + rowIndex;
    labels.forEach((label, index) => {
      write(bodyRow, startCol + index, label);
    });
    sortedCols.forEach(([colKey], colIndex) => {
      const bucket = buckets.get(`${rowKey}\u0002${colKey}`);
      const baseCol = startCol + rowFieldCount + colIndex * dataCount;
      dataSpecs.forEach((spec, dataIndex) => {
        const values = bucket?.[dataIndex] ?? [];
        const aggregate = aggregatePivotValues(values, spec.aggregation);
        if (aggregate !== undefined) write(bodyRow, baseCol + dataIndex, aggregate);
      });
    });
  });

  // Column grand total.
  const totalCol = startCol + rowFieldCount + sortedCols.length * dataCount;
  write(startRow + headerRows - 1, totalCol, 'Grand Total');
  sortedRows.forEach(([rowKey], rowIndex) => {
    const bodyRow = startRow + headerRows + rowIndex;
    dataSpecs.forEach((spec, dataIndex) => {
      const collected: (number | string | boolean | null | undefined)[] = [];
      for (const [colKey] of sortedCols) {
        collected.push(...(buckets.get(`${rowKey}\u0002${colKey}`)?.[dataIndex] ?? []));
      }
      const aggregate = aggregatePivotValues(collected, spec.aggregation);
      if (aggregate !== undefined) write(bodyRow, totalCol + dataIndex, aggregate);
    });
  });

  // Row grand total.
  const totalRow = startRow + headerRows + sortedRows.length;
  write(totalRow, startCol, 'Grand Total');
  sortedCols.forEach(([colKey], colIndex) => {
    const baseCol = startCol + rowFieldCount + colIndex * dataCount;
    dataSpecs.forEach((spec, dataIndex) => {
      const collected: (number | string | boolean | null | undefined)[] = [];
      for (const [rowKey] of sortedRows) {
        collected.push(...(buckets.get(`${rowKey}\u0002${colKey}`)?.[dataIndex] ?? []));
      }
      const aggregate = aggregatePivotValues(collected, spec.aggregation);
      if (aggregate !== undefined) write(totalRow, baseCol + dataIndex, aggregate);
    });
  });
  dataSpecs.forEach((spec, dataIndex) => {
    const collected: (number | string | boolean | null | undefined)[] = [];
    for (const bucket of buckets.values()) collected.push(...(bucket[dataIndex] ?? []));
    const aggregate = aggregatePivotValues(collected, spec.aggregation);
    if (aggregate !== undefined) write(totalRow, totalCol + dataIndex, aggregate);
  });

  return normalizeRange({
    start: { row: startRow, col: startCol },
    end: { row: totalRow, col: totalCol + Math.max(dataCount, 1) - 1 },
  });
}

function formatAbsoluteRange(range: CellRange): string {
  const normalized = normalizeRange(range);
  const cell = (ref: CellRef): string => `$${columnIndexToName(ref.col)}$${ref.row + 1}`;
  const start = cell(normalized.start);
  const end = cell(normalized.end);
  return start === end ? start : `${start}:${end}`;
}

function labelOf(value: string | number | boolean | null | undefined): string {
  if (value === null || value === undefined || value === '') return '(blank)';
  return String(value);
}

function defaultDataCaption(field: PivotDataFieldModel): string {
  const labels: Record<PivotAggregation, string> = {
    sum: 'Sum of',
    count: 'Count of',
    average: 'Average of',
    max: 'Max of',
    min: 'Min of',
    product: 'Product of',
    countNums: 'Count of',
    stdDev: 'StdDev of',
    stdDevp: 'StdDevp of',
    var: 'Var of',
    varp: 'Varp of',
  };
  return `${labels[field.aggregation]} ${field.name}`;
}

function sampleVariance(numbers: readonly number[]): number | undefined {
  if (numbers.length < 2) return undefined;
  const mean = numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
  const sum = numbers.reduce((total, value) => total + (value - mean) ** 2, 0);
  return sum / (numbers.length - 1);
}

function populationVariance(numbers: readonly number[]): number | undefined {
  if (numbers.length === 0) return undefined;
  const mean = numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
  const sum = numbers.reduce((total, value) => total + (value - mean) ** 2, 0);
  return sum / numbers.length;
}

function sampleStdDev(numbers: readonly number[]): number | undefined {
  const variance = sampleVariance(numbers);
  return variance === undefined ? undefined : Math.sqrt(variance);
}

function populationStdDev(numbers: readonly number[]): number | undefined {
  const variance = populationVariance(numbers);
  return variance === undefined ? undefined : Math.sqrt(variance);
}
