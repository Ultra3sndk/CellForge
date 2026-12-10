/**
 * Pivot-table helpers that do not depend on OOXML.
 *
 * Creating a pivot from a range, refreshing its layout into cells, and cloning
 * one live here so the grid and the file layer share one definition.
 */

import {
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  columnIndexToName,
  normalizeRange,
  parseCellKey,
  parseRange,
  quoteSheetName,
  toCellKey,
  type CellRange,
  type CellRef,
} from './address.js';
import { serialToParts } from './date.js';
import type {
  PivotAggregation,
  PivotCalculatedFieldModel,
  PivotDataFieldModel,
  PivotRowGroupingModel,
  PivotTableModel,
  SheetModel,
  WorkbookModel,
} from './types.js';
import { toCellModel } from './values.js';

let pivotIdCounter = 0;

/** Last materialized cell footprint per sheet and pivot id, so refresh clears only what it wrote. */
const pivotFootprints = new WeakMap<SheetModel, Map<string, CellRange>>();

/**
 * Copies recorded pivot footprints when cloning a worksheet.
 *
 * @internal
 */
export function copyPivotFootprints(source: SheetModel, target: SheetModel): void {
  const existing = pivotFootprints.get(source);
  if (existing === undefined || existing.size === 0) return;
  const copy = new Map<string, CellRange>();
  for (const [id, range] of existing) copy.set(id, normalizeRange(range));
  pivotFootprints.set(target, copy);
}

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
 * Computed purely from the workbook so independent workbooks do not share
 * mutable global state.
 *
 * @param workbook Workbook that already holds pivots.
 * @returns A positive cache id.
 */
export function nextPivotCacheId(workbook: WorkbookModel): number {
  let max = 0;
  for (const sheet of workbook.sheets) {
    for (const pivot of sheet.pivots ?? []) {
      if (Number.isInteger(pivot.cacheId) && pivot.cacheId > max) {
        max = pivot.cacheId;
      }
    }
  }
  for (const raw of workbook.preservedWorkbookElements.get('pivotCaches') ?? []) {
    for (const match of raw.matchAll(/\bcacheId="(\d+)"/g)) {
      const id = Number(match[1]);
      if (Number.isInteger(id) && id > max) max = id;
    }
  }
  return max + 1;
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
    ...(pivot.pageFilterValues === undefined
      ? {}
      : {
          pageFilterValues: Object.fromEntries(
            Object.entries(pivot.pageFilterValues).map(([k, vals]) => [k, [...vals]]),
          ),
        }),
    ...(pivot.rowGrouping === undefined ? {} : { rowGrouping: { ...pivot.rowGrouping } }),
    ...(pivot.calculatedFields === undefined
      ? {}
      : { calculatedFields: pivot.calculatedFields.map((cf) => ({ ...cf })) }),
  };
}

/**
 * Evaluates a pivot calculated field arithmetic formula against aggregated field sums.
 *
 * Supports `[Field Name]` references, numeric constants, `+`, `-`, `*`, `/`, unary
 * signs, and parentheses without using `eval`.
 */
export function evaluatePivotCalculatedFormula(
  formula: string,
  fieldValues: ReadonlyMap<string, number>,
): number | undefined {
  const normalizedValues = new Map<string, number>();
  for (const [key, value] of fieldValues) {
    normalizedValues.set(key.trim().toLocaleLowerCase(), value);
  }
  const src = formula.trim().replace(/^=/, '');
  if (src === '') return undefined;

  let pos = 0;
  const skipWs = (): void => {
    while (pos < src.length && /\s/.test(src[pos]!)) pos += 1;
  };

  const parseExpr = (): number | undefined => {
    let left = parseTerm();
    if (left === undefined) return undefined;
    for (;;) {
      skipWs();
      const ch = src[pos];
      if (ch !== '+' && ch !== '-') break;
      pos += 1;
      const right = parseTerm();
      if (right === undefined) return undefined;
      left = ch === '+' ? left + right : left - right;
    }
    return left;
  };

  const parseTerm = (): number | undefined => {
    let left = parseUnary();
    if (left === undefined) return undefined;
    for (;;) {
      skipWs();
      const ch = src[pos];
      if (ch !== '*' && ch !== '/') break;
      pos += 1;
      const right = parseUnary();
      if (right === undefined) return undefined;
      if (ch === '*') left *= right;
      else {
        if (right === 0) return undefined;
        left /= right;
      }
    }
    return left;
  };

  const parseUnary = (): number | undefined => {
    skipWs();
    if (src[pos] === '+') {
      pos += 1;
      return parseUnary();
    }
    if (src[pos] === '-') {
      pos += 1;
      const val = parseUnary();
      return val === undefined ? undefined : -val;
    }
    return parsePrimary();
  };

  const parsePrimary = (): number | undefined => {
    skipWs();
    if (src[pos] === '(') {
      pos += 1;
      const val = parseExpr();
      skipWs();
      if (src[pos] !== ')') return undefined;
      pos += 1;
      return val;
    }
    if (src[pos] === '[') {
      const close = src.indexOf(']', pos + 1);
      if (close < 0) return undefined;
      const fieldName = src.slice(pos + 1, close).trim().toLocaleLowerCase();
      pos = close + 1;
      return normalizedValues.get(fieldName) ?? 0;
    }
    const numMatch = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/.exec(src.slice(pos));
    if (numMatch !== null) {
      pos += numMatch[0].length;
      const value = Number(numMatch[0]);
      return Number.isFinite(value) ? value : undefined;
    }
    const identMatch = /^[\p{L}_][\p{L}\p{N}_]*/u.exec(src.slice(pos));
    if (identMatch !== null) {
      pos += identMatch[0].length;
      return normalizedValues.get(identMatch[0].toLocaleLowerCase()) ?? 0;
    }
    return undefined;
  };

  const result = parseExpr();
  skipWs();
  if (pos !== src.length || result === undefined || !Number.isFinite(result)) return undefined;
  return result;
}

/** Adds or replaces a calculated field on `pivot` and includes it in `dataFields` when absent. */
export function addPivotCalculatedField(pivot: PivotTableModel, field: PivotCalculatedFieldModel): void {
  const name = field.name.trim();
  const formula = field.formula.trim();
  if (name === '' || formula === '') throw new Error('Calculated field requires name and formula');
  const list = [...(pivot.calculatedFields ?? [])];
  const idx = list.findIndex((entry) => entry.name.toLocaleLowerCase() === name.toLocaleLowerCase());
  const normalized: PivotCalculatedFieldModel = { name, formula };
  if (idx >= 0) list[idx] = normalized;
  else list.push(normalized);
  pivot.calculatedFields = list;
  const inData = pivot.dataFields.some((df) => df.name.toLocaleLowerCase() === name.toLocaleLowerCase());
  if (!inData) {
    pivot.dataFields = [...pivot.dataFields, { name, aggregation: 'sum', caption: name }];
  }
}

/** Removes a calculated field by name from `pivot` (and from `dataFields`). */
export function removePivotCalculatedField(pivot: PivotTableModel, name: string): boolean {
  const needle = name.trim().toLocaleLowerCase();
  const list = pivot.calculatedFields ?? [];
  const next = list.filter((entry) => entry.name.toLocaleLowerCase() !== needle);
  if (next.length === list.length) return false;
  pivot.calculatedFields = next.length === 0 ? undefined : next;
  const remainingData = pivot.dataFields.filter((df) => df.name.toLocaleLowerCase() !== needle);
  if (remainingData.length > 0) pivot.dataFields = remainingData;
  return true;
}

/** Lists distinct display values for a source field of a pivot table (for interactive page filters). */
export function pivotDistinctFieldValues(
  workbook: WorkbookModel,
  sheet: SheetModel,
  pivot: PivotTableModel,
  fieldName: string,
): string[] {
  const sourceSheet = resolvePivotSourceSheet(workbook, pivot, sheet);
  const sourceRange = parsePivotSourceRange(pivot.sourceRef);
  if (sourceSheet === undefined || sourceRange === undefined) return [];
  const normalized = normalizeRange(sourceRange);
  const headers = pivotFieldNames(sourceSheet, normalized);
  const colOffset = headers.indexOf(fieldName);
  if (colOffset < 0) return [];
  const col = normalized.start.col + colOffset;
  const seen = new Set<string>();
  const out: string[] = [];
  for (let row = normalized.start.row + 1; row <= normalized.end.row; row += 1) {
    const cell = sourceSheet.cells.get(toCellKey({ row, col }));
    const raw =
      cell === undefined || cell.v === undefined || cell.t === 'z'
        ? null
        : cell.t === 'n' || cell.t === 'd'
          ? typeof cell.v === 'number'
            ? cell.v
            : Number(cell.v)
          : cell.t === 'b'
            ? Boolean(cell.v)
            : String(cell.v);
    const lbl = labelOf(raw);
    if (!seen.has(lbl)) {
      seen.add(lbl);
      out.push(lbl);
    }
  }
  return out.sort((a, b) => a.localeCompare(b));
}

function groupedLabelOf(
  value: string | number | boolean | null | undefined,
  fieldName: string,
  grouping: PivotRowGroupingModel | undefined,
  dateSystem: WorkbookModel['dateSystem'],
): string {
  if (grouping === undefined || grouping.field !== fieldName || typeof value !== 'number' || !Number.isFinite(value)) {
    return labelOf(value);
  }
  if (grouping.kind === 'numberStep') {
    const step = grouping.step !== undefined && grouping.step > 0 ? grouping.step : 10;
    const low = Math.floor(value / step) * step;
    const high = low + step;
    return `${low}-${high}`;
  }
  const parts = serialToParts(value, dateSystem);
  if (grouping.kind === 'year') return String(parts.year);
  return `${parts.year}-${String(parts.month).padStart(2, '0')}`;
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
  const used = new Set<string>();
  const names: string[] = [];
  for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
    const cell = sheet.cells.get(toCellKey({ row: normalized.start.row, col }));
    const raw =
      cell === undefined || cell.t === 'z'
        ? ''
        : cell.t === 's' && typeof cell.v === 'string'
          ? cell.v
          : cell.w !== undefined
            ? cell.w
            : cell.v === undefined
              ? ''
              : String(cell.v);
    const base = raw.trim() === '' ? `Field${col - normalized.start.col + 1}` : raw.trim();
    let name = base;
    let suffix = 2;
    while (used.has(name.toLocaleLowerCase())) {
      name = `${base}${suffix}`;
      suffix += 1;
    }
    used.add(name.toLocaleLowerCase());
    names.push(name);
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

  const rowFields =
    options.rowFields !== undefined ? [...options.rowFields] : fields[0] === undefined ? [] : [fields[0]];
  const colFields = options.colFields !== undefined ? [...options.colFields] : [];
  const pageFields = options.pageFields !== undefined ? [...options.pageFields] : [];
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
    const numeric = fields.find(
      (name) => !rowFields.includes(name) && !colFields.includes(name) && !pageFields.includes(name),
    );
    if (numeric === undefined) throw new Error('A pivot table needs at least one data field');
    dataFields = [{ name: numeric, aggregation: options.aggregation ?? 'sum' }];
  }

  const existing = new Set<string>();
  for (const candidate of workbook.sheets) {
    for (const pivot of candidate.pivots ?? []) {
      existing.add(pivot.name.toLocaleLowerCase());
    }
  }
  const requested = options.name?.trim();
  let name = requested !== undefined && requested !== '' ? requested : 'PivotTable1';
  if (existing.has(name.toLocaleLowerCase())) {
    const stem = name.replace(/\d+$/, '') || 'PivotTable';
    let suffix = 2;
    while (existing.has(`${stem}${suffix}`.toLocaleLowerCase())) suffix += 1;
    name = `${stem}${suffix}`;
  }

  let location: string;
  if (options.location !== undefined) {
    const bang = options.location.lastIndexOf('!');
    const a1 = bang < 0 ? options.location : options.location.slice(bang + 1);
    const parsedLocation = parseCellKey(a1);
    if (parsedLocation === undefined) {
      throw new Error(`Invalid pivot location: ${options.location}`);
    }
    location = toCellKey(parsedLocation);
  } else {
    const defaultCol = Math.min(normalized.end.col + 2, MAX_COLUMN_INDEX);
    location = toCellKey({ row: normalized.start.row, col: defaultCol });
  }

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
  pivotFootprints.get(sheet)?.delete(pivotId);
  return true;
}

/**
 * Resolves the worksheet that holds a pivot's source cells.
 *
 * Uses `fallback` only when `sourceRef` carries no sheet qualifier; when a
 * sheet name is stated and does not exist in `workbook`, returns `undefined`.
 *
 * @param workbook Workbook owning the sheets.
 * @param pivot Pivot whose `sourceRef` may be sheet-qualified.
 * @param fallback Sheet that owns the pivot layout.
 * @returns The source sheet, or `undefined` when the named sheet is unknown.
 */
export function resolvePivotSourceSheet(
  workbook: WorkbookModel,
  pivot: PivotTableModel,
  fallback: SheetModel,
): SheetModel | undefined {
  const bang = pivot.sourceRef.lastIndexOf('!');
  if (bang < 0) return fallback;
  const raw = pivot.sourceRef.slice(0, bang).trim();
  if (raw === '') return undefined;
  const name = raw.startsWith("'") && raw.endsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw;
  const wanted = name.toLocaleLowerCase();
  return workbook.sheets.find((sheet) => sheet.name.toLocaleLowerCase() === wanted);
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
  if (aggregation === 'count') {
    let count = 0;
    for (const value of values) {
      if (value !== null && value !== undefined) count += 1;
    }
    return count === 0 ? undefined : count;
  }
  const numbers = values.filter((value): value is number => typeof value === 'number' && Number.isFinite(value));
  if (aggregation === 'countNums') return numbers.length === 0 ? undefined : numbers.length;
  if (numbers.length === 0) return undefined;
  switch (aggregation) {
    case 'sum':
      return numbers.reduce((sum, value) => sum + value, 0);
    case 'average':
      return numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
    case 'max': {
      let best = numbers[0]!;
      for (let index = 1; index < numbers.length; index += 1) {
        if (numbers[index]! > best) best = numbers[index]!;
      }
      return best;
    }
    case 'min': {
      let best = numbers[0]!;
      for (let index = 1; index < numbers.length; index += 1) {
        if (numbers[index]! < best) best = numbers[index]!;
      }
      return best;
    }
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
 * top, one block of value columns per data field. Grand totals close each axis
 * that has grouping fields.
 *
 * Only the previously materialized footprint (when known) and the new layout
 * footprint are cleared, bounded strictly to the worksheet limits, so adjacent
 * user cells are never touched.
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

  // Validate page fields exist in the source headers and filter source rows by pageFilterValues + active slicers.
  const pageSpecs = pivot.pageFields.map((name) => ({
    name,
    index: indexOf(name),
    allowed: pivot.pageFilterValues?.[name],
  }));
  const slicerSpecs: Array<{ index: number; allowed: string[] }> = [];
  for (const candidateSheet of workbook.sheets) {
    for (const slicer of candidateSheet.slicers ?? []) {
      if (slicer.pivotId !== pivot.id) continue;
      if (slicer.selectedValues === undefined || slicer.selectedValues.length === 0) continue;
      const fieldIdx = headers.indexOf(slicer.field);
      if (fieldIdx >= 0) slicerSpecs.push({ index: fieldIdx, allowed: slicer.selectedValues });
    }
  }
  const filteredRows = rows.filter(
    (row) =>
      pageSpecs.every((spec) => {
        if (spec.allowed === undefined || spec.allowed.length === 0) return true;
        return spec.allowed.includes(labelOf(row[spec.index]));
      }) &&
      slicerSpecs.every((spec) => spec.allowed.includes(labelOf(row[spec.index]))),
  );

  const calcByName = new Map<string, PivotCalculatedFieldModel>();
  for (const cf of pivot.calculatedFields ?? []) {
    calcByName.set(cf.name.toLocaleLowerCase(), cf);
  }

  const rowIndexes = pivot.rowFields.map(indexOf);
  const colIndexes = pivot.colFields.map(indexOf);
  type DataSpec =
    | { kind: 'source'; index: number; aggregation: PivotAggregation; caption: string }
    | { kind: 'calc'; calc: PivotCalculatedFieldModel; caption: string };
  const dataSpecs: DataSpec[] = pivot.dataFields.map((field) => {
    const calc = calcByName.get(field.name.toLocaleLowerCase());
    if (calc !== undefined) {
      return { kind: 'calc', calc, caption: field.caption ?? calc.name };
    }
    return {
      kind: 'source',
      index: indexOf(field.name),
      aggregation: field.aggregation,
      caption: field.caption ?? defaultDataCaption(field),
    };
  });

  const rowKeys = new Map<string, string[]>();
  const colKeys = new Map<string, string[]>();
  const buckets = new Map<string, Row[]>();

  for (const row of filteredRows) {
    const rowLabels = rowIndexes.map((index, pos) =>
      groupedLabelOf(row[index], pivot.rowFields[pos]!, pivot.rowGrouping, workbook.dateSystem),
    );
    const colLabels = colIndexes.map((index) => labelOf(row[index]));
    const rowKey = rowLabels.join('\u0001');
    const colKey = colLabels.join('\u0001');
    rowKeys.set(rowKey, rowLabels);
    colKeys.set(colKey, colLabels);
    const key = `${rowKey}\u0002${colKey}`;
    let bucket = buckets.get(key);
    if (bucket === undefined) {
      bucket = [];
      buckets.set(key, bucket);
    }
    bucket.push(row);
  }

  const evaluateSpec = (spec: DataSpec, bucketRows: readonly Row[]): number | undefined => {
    if (spec.kind === 'source') {
      const vals = bucketRows.map((row) => row[spec.index]);
      return aggregatePivotValues(vals, spec.aggregation);
    }
    if (bucketRows.length === 0) return undefined;
    const sums = new Map<string, number>();
    for (let h = 0; h < headers.length; h += 1) {
      let total = 0;
      for (const row of bucketRows) {
        const v = row[h];
        if (typeof v === 'number' && Number.isFinite(v)) total += v;
      }
      sums.set(headers[h]!, total);
    }
    return evaluatePivotCalculatedFormula(spec.calc.formula, sums);
  };

  const sortedRows = [...rowKeys.entries()].sort((left, right) => left[0].localeCompare(right[0]));
  const sortedCols = [...colKeys.entries()].sort((left, right) => left[0].localeCompare(right[0]));
  if (sortedCols.length === 0) sortedCols.push(['', []]);

  const origin = parseCellKey(
    pivot.location.includes('!') ? pivot.location.slice(pivot.location.lastIndexOf('!') + 1) : pivot.location,
  );
  if (origin === undefined) return undefined;

  const rowFieldCount = Math.max(pivot.rowFields.length, 1);
  const colFieldCount = pivot.colFields.length;
  const dataCount = dataSpecs.length;
  // Without column fields, row headers and data captions share a single header row.
  const headerRows = colFieldCount === 0 ? 1 : colFieldCount + (dataCount > 1 ? 1 : 0);
  const startRow = origin.row;
  const startCol = origin.col;

  const hasColTotals = colFieldCount > 0;
  const bodyCols = rowFieldCount + sortedCols.length * dataCount;
  const totalCol = startCol + bodyCols;
  const layoutEndCol = hasColTotals
    ? totalCol + Math.max(dataCount, 1) - 1
    : startCol + Math.max(bodyCols, 1) - 1;
  const totalRow = startRow + headerRows + sortedRows.length;

  const clampedRange = normalizeRange({
    start: { row: startRow, col: startCol },
    end: {
      row: Math.min(totalRow, MAX_ROW_INDEX),
      col: Math.min(layoutEndCol, MAX_COLUMN_INDEX),
    },
  });

  const clearRangeBounded = (range: CellRange): void => {
    const r0 = Math.max(0, range.start.row);
    const r1 = Math.min(MAX_ROW_INDEX, range.end.row);
    const c0 = Math.max(0, range.start.col);
    const c1 = Math.min(MAX_COLUMN_INDEX, range.end.col);
    for (let row = r0; row <= r1; row += 1) {
      for (let col = c0; col <= c1; col += 1) {
        sheet.cells.delete(toCellKey({ row, col }));
      }
    }
  };

  let sheetFootprints = pivotFootprints.get(sheet);
  const previousFootprint = sheetFootprints?.get(pivot.id);
  if (previousFootprint !== undefined) clearRangeBounded(previousFootprint);
  clearRangeBounded(clampedRange);

  const write = (row: number, col: number, value: unknown): void => {
    if (row < 0 || row > MAX_ROW_INDEX || col < 0 || col > MAX_COLUMN_INDEX) return;
    const key = toCellKey({ row, col });
    const cell = toCellModel(value);
    if (cell === undefined) sheet.cells.delete(key);
    else sheet.cells.set(key, cell);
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
      const bucket = buckets.get(`${rowKey}\u0002${colKey}`) ?? [];
      const baseCol = startCol + rowFieldCount + colIndex * dataCount;
      dataSpecs.forEach((spec, dataIndex) => {
        const aggregate = evaluateSpec(spec, bucket);
        if (aggregate !== undefined) write(bodyRow, baseCol + dataIndex, aggregate);
      });
    });
  });

  // Column grand total (only meaningful when column fields split each row across columns).
  if (hasColTotals) {
    if (dataCount > 1) {
      write(startRow, totalCol, 'Grand Total');
      dataSpecs.forEach((spec, dataIndex) => {
        write(startRow + colFieldCount, totalCol + dataIndex, spec.caption);
      });
    } else {
      write(startRow + headerRows - 1, totalCol, 'Grand Total');
    }
    sortedRows.forEach(([rowKey], rowIndex) => {
      const bodyRow = startRow + headerRows + rowIndex;
      const collected: Row[] = [];
      for (const [colKey] of sortedCols) {
        collected.push(...(buckets.get(`${rowKey}\u0002${colKey}`) ?? []));
      }
      dataSpecs.forEach((spec, dataIndex) => {
        const aggregate = evaluateSpec(spec, collected);
        if (aggregate !== undefined) write(bodyRow, totalCol + dataIndex, aggregate);
      });
    });
  }

  // Row grand total.
  write(totalRow, startCol, 'Grand Total');
  sortedCols.forEach(([colKey], colIndex) => {
    const baseCol = startCol + rowFieldCount + colIndex * dataCount;
    const collected: Row[] = [];
    for (const [rowKey] of sortedRows) {
      collected.push(...(buckets.get(`${rowKey}\u0002${colKey}`) ?? []));
    }
    dataSpecs.forEach((spec, dataIndex) => {
      const aggregate = evaluateSpec(spec, collected);
      if (aggregate !== undefined) write(totalRow, baseCol + dataIndex, aggregate);
    });
  });
  if (hasColTotals) {
    const allRows: Row[] = [];
    for (const bucket of buckets.values()) allRows.push(...bucket);
    dataSpecs.forEach((spec, dataIndex) => {
      const aggregate = evaluateSpec(spec, allRows);
      if (aggregate !== undefined) write(totalRow, totalCol + dataIndex, aggregate);
    });
  }

  if (sheetFootprints === undefined) {
    sheetFootprints = new Map();
    pivotFootprints.set(sheet, sheetFootprints);
  }
  sheetFootprints.set(pivot.id, clampedRange);

  return clampedRange;
}

/** Matching source records returned by a pivot table drill-down. */
export interface PivotDrillDownResult {
  headers: string[];
  rows: (string | number | boolean | null)[][];
}

/**
 * Extracts all source rows backing a pivot table (optionally narrowed to specific
 * row/column group labels) while honoring active page filters and slicers.
 */
export function extractPivotDrillDownRows(
  workbook: WorkbookModel,
  sheet: SheetModel,
  pivot: PivotTableModel,
  filter: { rowLabels?: Record<string, string>; colLabels?: Record<string, string> } = {},
): PivotDrillDownResult {
  const sourceSheet = resolvePivotSourceSheet(workbook, pivot, sheet);
  const sourceRange = parsePivotSourceRange(pivot.sourceRef);
  if (sourceSheet === undefined || sourceRange === undefined) return { headers: [], rows: [] };
  const normalized = normalizeRange(sourceRange);
  const headers = pivotFieldNames(sourceSheet, normalized);

  const pageSpecs = pivot.pageFields
    .map((name) => ({ index: headers.indexOf(name), allowed: pivot.pageFilterValues?.[name] }))
    .filter((spec) => spec.index >= 0 && spec.allowed !== undefined && spec.allowed.length > 0);
  const slicerSpecs: Array<{ index: number; allowed: string[] }> = [];
  for (const candidateSheet of workbook.sheets) {
    for (const slicer of candidateSheet.slicers ?? []) {
      if (slicer.pivotId !== pivot.id) continue;
      if (slicer.selectedValues === undefined || slicer.selectedValues.length === 0) continue;
      const idx = headers.indexOf(slicer.field);
      if (idx >= 0) slicerSpecs.push({ index: idx, allowed: slicer.selectedValues });
    }
  }
  const rowMatchers = Object.entries(filter.rowLabels ?? {})
    .map(([field, wanted]) => ({ field, index: headers.indexOf(field), wanted }))
    .filter((m) => m.index >= 0);
  const colMatchers = Object.entries(filter.colLabels ?? {})
    .map(([field, wanted]) => ({ index: headers.indexOf(field), wanted }))
    .filter((m) => m.index >= 0);

  const matched: (string | number | boolean | null)[][] = [];
  for (let row = normalized.start.row + 1; row <= normalized.end.row; row += 1) {
    const record: (string | number | boolean | null)[] = [];
    for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
      const cell = sourceSheet.cells.get(toCellKey({ row, col }));
      if (cell === undefined || cell.v === undefined || cell.t === 'z') record.push(null);
      else if (cell.t === 'n' || cell.t === 'd') record.push(typeof cell.v === 'number' ? cell.v : Number(cell.v));
      else if (cell.t === 'b') record.push(Boolean(cell.v));
      else record.push(String(cell.v));
    }
    if (!pageSpecs.every((spec) => spec.allowed!.includes(labelOf(record[spec.index])))) continue;
    if (!slicerSpecs.every((spec) => spec.allowed.includes(labelOf(record[spec.index])))) continue;
    if (
      !rowMatchers.every(
        (m) => groupedLabelOf(record[m.index], m.field, pivot.rowGrouping, workbook.dateSystem) === m.wanted,
      )
    ) {
      continue;
    }
    if (!colMatchers.every((m) => labelOf(record[m.index]) === m.wanted)) continue;
    matched.push(record);
  }
  return { headers, rows: matched };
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
