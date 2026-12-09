/**
 * Daily Excel worksheet operations: multi-column sort, auto-filter evaluation,
 * remove duplicates, text-to-columns, paste special, freeze panes, defined
 * names CRUD, and cell hyperlinks.
 *
 * Pure domain module (zero DOM / Node imports) mutating or building model state
 * cleanly so both the UI and tests exercise identical semantics.
 */

import {
  formatRangeA1,
  normalizeRange,
  parseCellKey,
  parseRange,
  toCellKey,
  type CellKey,
  type CellRange,
} from './address.js';
import { internStyle, resolveStyle } from './styles.js';
import type {
  CellModel,
  DefinedNameModel,
  HyperlinkModel,
  SheetModel,
  WorkbookModel,
} from './types.js';
import { cellDisplayText, cellNumericValue, toCellModel } from './values.js';
import { getUsedRange, setCell } from './workbook.js';

// ---------------------------------------------------------------------------
// Multi-column Sort
// ---------------------------------------------------------------------------

/** One sort criterion (column index relative to worksheet 0-based columns). */
export interface SortKey {
  column: number;
  direction: 'asc' | 'desc';
  caseSensitive?: boolean;
}

/** Options for {@link sortSheetRange}. */
export interface SortRangeOptions {
  hasHeader?: boolean;
  keys: readonly SortKey[];
}

function cellSortRank(cell: CellModel | undefined): number {
  if (cell === undefined || cell.t === 'z' || cell.v === undefined || cell.v === '') return 4; // blanks always last
  if (cell.t === 'n' || cell.t === 'd') return 0;
  if (cell.t === 's') return 1;
  if (cell.t === 'b') return 2;
  return 3; // errors
}

function compareCellsForSort(
  left: CellModel | undefined,
  right: CellModel | undefined,
  direction: 'asc' | 'desc',
  caseSensitive: boolean,
): number {
  const rankLeft = cellSortRank(left);
  const rankRight = cellSortRank(right);
  // Excel keeps blank cells at the bottom regardless of sort direction.
  if (rankLeft === 4 && rankRight === 4) return 0;
  if (rankLeft === 4) return 1;
  if (rankRight === 4) return -1;

  const sign = direction === 'desc' ? -1 : 1;
  if (rankLeft !== rankRight) return (rankLeft - rankRight) * sign;

  if (rankLeft === 0) {
    const a = Number(left!.v);
    const b = Number(right!.v);
    return (a - b) * sign;
  }
  if (rankLeft === 2) {
    return ((left!.v === true ? 1 : 0) - (right!.v === true ? 1 : 0)) * sign;
  }
  const aText = String(left!.v ?? '');
  const bText = String(right!.v ?? '');
  const cmp = caseSensitive
    ? aText.localeCompare(bText)
    : aText.toLocaleLowerCase().localeCompare(bText.toLocaleLowerCase());
  return cmp * sign;
}

/**
 * Sorts rows inside `range` by one or more column keys while keeping every
 * cell's style, formula, format, and hyperlink attached to its row.
 */
export function sortSheetRange(sheet: SheetModel, range: CellRange, options: SortRangeOptions): number {
  if (options.keys.length === 0) return 0;
  const norm = normalizeRange(range);
  const dataStartRow = options.hasHeader === true ? norm.start.row + 1 : norm.start.row;
  if (dataStartRow > norm.end.row) return 0;

  interface RowSnapshot {
    originalRow: number;
    cells: Map<number, CellModel>;
  }
  const rows: RowSnapshot[] = [];
  for (let row = dataStartRow; row <= norm.end.row; row += 1) {
    const cells = new Map<number, CellModel>();
    for (let col = norm.start.col; col <= norm.end.col; col += 1) {
      const existing = sheet.cells.get(toCellKey({ row, col }));
      if (existing !== undefined) {
        cells.set(col, { ...existing, ...(existing.l === undefined ? {} : { l: { ...existing.l } }) });
      }
    }
    rows.push({ originalRow: row, cells });
  }

  rows.sort((left, right) => {
    for (const key of options.keys) {
      const cmp = compareCellsForSort(
        left.cells.get(key.column),
        right.cells.get(key.column),
        key.direction,
        key.caseSensitive === true,
      );
      if (cmp !== 0) return cmp;
    }
    return left.originalRow - right.originalRow;
  });

  rows.forEach((snapshot, offset) => {
    const targetRow = dataStartRow + offset;
    for (let col = norm.start.col; col <= norm.end.col; col += 1) {
      const key = toCellKey({ row: targetRow, col });
      const cell = snapshot.cells.get(col);
      if (cell === undefined) sheet.cells.delete(key);
      else sheet.cells.set(key, cell);
    }
  });
  return rows.length;
}

// ---------------------------------------------------------------------------
// Interactive Auto-Filter
// ---------------------------------------------------------------------------

/** Column predicate for worksheet auto-filtering. */
export type ColumnFilterPredicate =
  | { kind: 'values'; allowed: readonly string[] }
  | { kind: 'contains'; text: string; caseSensitive?: boolean }
  | { kind: 'startsWith'; text: string; caseSensitive?: boolean }
  | { kind: 'endsWith'; text: string; caseSensitive?: boolean }
  | { kind: 'gt'; value: number }
  | { kind: 'gte'; value: number }
  | { kind: 'lt'; value: number }
  | { kind: 'lte'; value: number }
  | { kind: 'eq'; value: string | number }
  | { kind: 'neq'; value: string | number }
  | { kind: 'between'; min: number; max: number }
  | { kind: 'blank' }
  | { kind: 'nonBlank' };

/** One column filter criterion (0-based worksheet column index). */
export interface ColumnFilterRule {
  column: number;
  predicate: ColumnFilterPredicate;
}

/** Collects distinct display values for `column` below the header row of `range`. */
export function getDistinctColumnValues(sheet: SheetModel, range: CellRange, column: number): string[] {
  const norm = normalizeRange(range);
  const seen = new Set<string>();
  const values: string[] = [];
  for (let row = norm.start.row + 1; row <= norm.end.row; row += 1) {
    const cell = sheet.cells.get(toCellKey({ row, col: column }));
    const text = cell === undefined || cell.t === 'z' ? '' : cellDisplayText(cell);
    if (!seen.has(text)) {
      seen.add(text);
      values.push(text);
    }
  }
  return values.sort((a, b) => a.localeCompare(b));
}

function matchesColumnFilter(cell: CellModel | undefined, predicate: ColumnFilterPredicate): boolean {
  const isEmpty = cell === undefined || cell.t === 'z' || cellDisplayText(cell) === '';
  const text = cell === undefined || cell.t === 'z' ? '' : cellDisplayText(cell);
  const num = cell === undefined ? undefined : cellNumericValue(cell);

  switch (predicate.kind) {
    case 'values':
      return predicate.allowed.includes(text);
    case 'blank':
      return isEmpty;
    case 'nonBlank':
      return !isEmpty;
    case 'contains': {
      const a = predicate.caseSensitive === true ? text : text.toLocaleLowerCase();
      const b = predicate.caseSensitive === true ? predicate.text : predicate.text.toLocaleLowerCase();
      return a.includes(b);
    }
    case 'startsWith': {
      const a = predicate.caseSensitive === true ? text : text.toLocaleLowerCase();
      const b = predicate.caseSensitive === true ? predicate.text : predicate.text.toLocaleLowerCase();
      return a.startsWith(b);
    }
    case 'endsWith': {
      const a = predicate.caseSensitive === true ? text : text.toLocaleLowerCase();
      const b = predicate.caseSensitive === true ? predicate.text : predicate.text.toLocaleLowerCase();
      return a.endsWith(b);
    }
    case 'gt':
      return num !== undefined && num > predicate.value;
    case 'gte':
      return num !== undefined && num >= predicate.value;
    case 'lt':
      return num !== undefined && num < predicate.value;
    case 'lte':
      return num !== undefined && num <= predicate.value;
    case 'between': {
      const lo = Math.min(predicate.min, predicate.max);
      const hi = Math.max(predicate.min, predicate.max);
      return num !== undefined && num >= lo && num <= hi;
    }
    case 'eq':
      return typeof predicate.value === 'number'
        ? num === predicate.value
        : text.toLocaleLowerCase() === predicate.value.toLocaleLowerCase();
    case 'neq':
      return typeof predicate.value === 'number'
        ? num !== predicate.value
        : text.toLocaleLowerCase() !== predicate.value.toLocaleLowerCase();
  }
}

/**
 * Sets `sheet.autoFilter` to `range` and hides every data row that does not
 * satisfy all column filter rules.
 */
export function applySheetFilter(
  sheet: SheetModel,
  range: CellRange,
  rules: readonly ColumnFilterRule[],
): { visibleRows: number; hiddenRows: number } {
  const norm = normalizeRange(range);
  sheet.autoFilter = norm;
  let visibleRows = 0;
  let hiddenRows = 0;
  for (let row = norm.start.row + 1; row <= norm.end.row; row += 1) {
    const keep = rules.every((rule) =>
      matchesColumnFilter(sheet.cells.get(toCellKey({ row, col: rule.column })), rule.predicate),
    );
    if (keep) {
      sheet.hiddenRows.delete(row);
      visibleRows += 1;
    } else {
      sheet.hiddenRows.add(row);
      hiddenRows += 1;
    }
  }
  return { visibleRows, hiddenRows };
}

/** Unhides every row inside the sheet's auto-filter range and optionally clears `autoFilter`. */
export function clearSheetFilter(sheet: SheetModel, removeAutoFilter = false): number {
  const range = sheet.autoFilter ?? getUsedRange(sheet);
  let shown = 0;
  if (range !== undefined) {
    const norm = normalizeRange(range);
    for (let row = norm.start.row; row <= norm.end.row; row += 1) {
      if (sheet.hiddenRows.delete(row)) shown += 1;
    }
  }
  if (removeAutoFilter) delete sheet.autoFilter;
  return shown;
}

// ---------------------------------------------------------------------------
// Remove Duplicates
// ---------------------------------------------------------------------------

/** Options for {@link removeDuplicateRows}. */
export interface RemoveDuplicatesOptions {
  /** 0-based worksheet column indices to compare; defaults to every column in `range`. */
  columns?: readonly number[];
  hasHeader?: boolean;
  caseSensitive?: boolean;
}

/** Removes duplicate rows inside `range`, shifting remaining rows upward. */
export function removeDuplicateRows(
  sheet: SheetModel,
  range: CellRange,
  options: RemoveDuplicatesOptions = {},
): { removedCount: number; keptCount: number } {
  const norm = normalizeRange(range);
  const startRow = options.hasHeader === true ? norm.start.row + 1 : norm.start.row;
  if (startRow > norm.end.row) return { removedCount: 0, keptCount: 0 };

  const keyCols =
    options.columns !== undefined && options.columns.length > 0
      ? options.columns
      : Array.from({ length: norm.end.col - norm.start.col + 1 }, (_v, i) => norm.start.col + i);

  const seen = new Set<string>();
  const keptRows: Map<number, CellModel>[] = [];
  let removedCount = 0;

  for (let row = startRow; row <= norm.end.row; row += 1) {
    const signature = keyCols
      .map((col) => {
        const cell = sheet.cells.get(toCellKey({ row, col }));
        const raw = cell === undefined || cell.t === 'z' ? '' : cellDisplayText(cell);
        return options.caseSensitive === true ? raw : raw.toLocaleLowerCase();
      })
      .join('\u001f');
    if (seen.has(signature)) {
      removedCount += 1;
      continue;
    }
    seen.add(signature);
    const snapshot = new Map<number, CellModel>();
    for (let col = norm.start.col; col <= norm.end.col; col += 1) {
      const existing = sheet.cells.get(toCellKey({ row, col }));
      if (existing !== undefined) {
        snapshot.set(col, { ...existing, ...(existing.l === undefined ? {} : { l: { ...existing.l } }) });
      }
    }
    keptRows.push(snapshot);
  }

  for (let offset = 0; offset <= norm.end.row - startRow; offset += 1) {
    const targetRow = startRow + offset;
    const rowData = keptRows[offset];
    for (let col = norm.start.col; col <= norm.end.col; col += 1) {
      const key = toCellKey({ row: targetRow, col });
      const cell = rowData?.get(col);
      if (cell === undefined) sheet.cells.delete(key);
      else sheet.cells.set(key, cell);
    }
  }
  return { removedCount, keptCount: keptRows.length };
}

// ---------------------------------------------------------------------------
// Text to Columns
// ---------------------------------------------------------------------------

/** Options for {@link textToColumns}. */
export interface TextToColumnsOptions {
  /** Delimiter string (e.g. `,`, `;`, `\t`, ` `). Ignored when `fixedWidths` is supplied. */
  delimiter?: string;
  /** Optional fixed column character widths. */
  fixedWidths?: readonly number[];
  /** Treat consecutive delimiters as one. */
  treatConsecutiveAsOne?: boolean;
  /** Trim whitespace around split tokens. */
  trim?: boolean;
  /** Parse numeric and boolean tokens into typed cells (default `true`). */
  parseTypes?: boolean;
}

function splitDelimitedLine(line: string, delimiter: string, mergeConsecutive: boolean): string[] {
  if (delimiter === '') return [line];
  const parts: string[] = [];
  let current = '';
  let inQuotes = false;
  let i = 0;
  while (i < line.length) {
    const ch = line[i]!;
    if (inQuotes) {
      if (ch === '"' && line[i + 1] === '"') {
        current += '"';
        i += 2;
      } else if (ch === '"') {
        inQuotes = false;
        i += 1;
      } else {
        current += ch;
        i += 1;
      }
      continue;
    }
    if (ch === '"' && current === '') {
      inQuotes = true;
      i += 1;
      continue;
    }
    if (line.startsWith(delimiter, i)) {
      parts.push(current);
      current = '';
      i += delimiter.length;
      if (mergeConsecutive) {
        while (line.startsWith(delimiter, i)) i += delimiter.length;
      }
      continue;
    }
    current += ch;
    i += 1;
  }
  parts.push(current);
  return parts;
}

function splitFixedWidthLine(line: string, widths: readonly number[]): string[] {
  const parts: string[] = [];
  let cursor = 0;
  for (const width of widths) {
    const step = Math.max(1, Math.round(width));
    parts.push(line.slice(cursor, cursor + step));
    cursor += step;
    if (cursor >= line.length) break;
  }
  if (cursor < line.length) parts.push(line.slice(cursor));
  return parts;
}

function coerceSplitToken(raw: string, parseTypes: boolean): string | number | boolean {
  if (!parseTypes) return raw;
  const trimmed = raw.trim();
  if (trimmed === '') return '';
  if (/^true$/i.test(trimmed)) return true;
  if (/^false$/i.test(trimmed)) return false;
  if (/^[+-]?\d+(?:[.,]\d+)?$/.test(trimmed)) {
    const num = Number(trimmed.replace(',', '.'));
    if (Number.isFinite(num)) return num;
  }
  return raw;
}

/** Splits text in the leftmost column of `range` across adjacent columns. */
export function textToColumns(
  sheet: SheetModel,
  range: CellRange,
  options: TextToColumnsOptions = {},
): { splitRows: number; maxColumns: number } {
  const norm = normalizeRange(range);
  const sourceCol = norm.start.col;
  const delimiter = options.delimiter ?? ',';
  const parseTypes = options.parseTypes ?? true;
  let splitRows = 0;
  let maxColumns = 0;

  for (let row = norm.start.row; row <= norm.end.row; row += 1) {
    const cell = sheet.cells.get(toCellKey({ row, col: sourceCol }));
    if (cell === undefined || cell.t === 'z') continue;
    const text = cellDisplayText(cell);
    if (text === '') continue;
    const tokens =
      options.fixedWidths !== undefined && options.fixedWidths.length > 0
        ? splitFixedWidthLine(text, options.fixedWidths)
        : splitDelimitedLine(text, delimiter, options.treatConsecutiveAsOne === true);
    splitRows += 1;
    maxColumns = Math.max(maxColumns, tokens.length);
    tokens.forEach((rawToken, offset) => {
      const cleaned = options.trim === false ? rawToken : rawToken.trim();
      const targetKey = toCellKey({ row, col: sourceCol + offset });
      if (cleaned === '') {
        sheet.cells.delete(targetKey);
      } else {
        const coerced = coerceSplitToken(cleaned, parseTypes);
        const existingStyle = offset === 0 ? cell.s : sheet.cells.get(targetKey)?.s;
        const nextCell = toCellModel(coerced);
        if (nextCell === undefined) {
          sheet.cells.delete(targetKey);
        } else {
          if (existingStyle !== undefined) nextCell.s = existingStyle;
          sheet.cells.set(targetKey, nextCell);
        }
      }
    });
  }
  return { splitRows, maxColumns };
}

// ---------------------------------------------------------------------------
// Paste Special
// ---------------------------------------------------------------------------

/** Paste special transfer mode. */
export type PasteSpecialMode =
  | 'values'
  | 'formulas'
  | 'formats'
  | 'transpose'
  | 'valuesAndFormats'
  | 'add'
  | 'subtract'
  | 'multiply'
  | 'divide';

/**
 * Copies `sourceRange` from `sourceSheet` onto `destinationCell` in `targetSheet`
 * using the requested Excel Paste Special mode.
 */
export function pasteSpecialRange(
  workbook: WorkbookModel,
  sourceSheet: SheetModel,
  sourceRange: CellRange,
  targetSheet: SheetModel,
  destinationCell: CellKey,
  mode: PasteSpecialMode,
): CellRange {
  const norm = normalizeRange(sourceRange);
  const dest = parseCellKey(destinationCell);
  if (dest === undefined) throw new Error(`Invalid paste destination: ${destinationCell}`);

  const rowCount = norm.end.row - norm.start.row + 1;
  const colCount = norm.end.col - norm.start.col + 1;
  const snapshot: (CellModel | undefined)[][] = [];
  for (let r = 0; r < rowCount; r += 1) {
    const line: (CellModel | undefined)[] = [];
    for (let c = 0; c < colCount; c += 1) {
      const existing = sourceSheet.cells.get(toCellKey({ row: norm.start.row + r, col: norm.start.col + c }));
      line.push(existing === undefined ? undefined : { ...existing });
    }
    snapshot.push(line);
  }

  const outRows = mode === 'transpose' ? colCount : rowCount;
  const outCols = mode === 'transpose' ? rowCount : colCount;

  for (let r = 0; r < outRows; r += 1) {
    for (let c = 0; c < outCols; c += 1) {
      const src = mode === 'transpose' ? snapshot[c]?.[r] : snapshot[r]?.[c];
      const key = toCellKey({ row: dest.row + r, col: dest.col + c });
      const existing = targetSheet.cells.get(key);

      if (src === undefined) {
        if (mode === 'values' || mode === 'formulas' || mode === 'transpose' || mode === 'valuesAndFormats') {
          targetSheet.cells.delete(key);
        }
        continue;
      }

      if (mode === 'formats') {
        const next: CellModel = existing === undefined ? { t: 'z' } : { ...existing };
        if (src.s !== undefined) {
          next.s = internStyle(workbook.styles, resolveStyle(workbook, src.s));
        } else {
          delete next.s;
        }
        if (src.z !== undefined) next.z = src.z;
        else delete next.z;
        targetSheet.cells.set(key, next);
        continue;
      }

      if (mode === 'values') {
        const next: CellModel =
          src.v === undefined ? { t: 'z' } : { t: src.t, v: src.v };
        if (existing?.s !== undefined) next.s = existing.s;
        if (existing?.z !== undefined) next.z = existing.z;
        targetSheet.cells.set(key, next);
        continue;
      }

      if (mode === 'valuesAndFormats') {
        const next: CellModel =
          src.v === undefined ? { t: 'z' } : { t: src.t, v: src.v };
        if (src.s !== undefined) next.s = src.s;
        if (src.z !== undefined) next.z = src.z;
        targetSheet.cells.set(key, next);
        continue;
      }

      if (mode === 'formulas') {
        const next: CellModel = { ...src };
        if (existing?.s !== undefined) next.s = existing.s;
        else delete next.s;
        if (existing?.z !== undefined) next.z = existing.z;
        else delete next.z;
        targetSheet.cells.set(key, next);
        continue;
      }

      if (mode === 'transpose') {
        const next: CellModel = { ...src, ...(src.l === undefined ? {} : { l: { ...src.l } }) };
        targetSheet.cells.set(key, next);
        continue;
      }

      // Arithmetic paste operations (add / subtract / multiply / divide).
      const srcNum = cellNumericValue(src);
      if (srcNum === undefined) continue;
      const baseNum = existing === undefined ? 0 : (cellNumericValue(existing) ?? 0);
      let computed: number | undefined;
      if (mode === 'add') computed = baseNum + srcNum;
      else if (mode === 'subtract') computed = baseNum - srcNum;
      else if (mode === 'multiply') computed = baseNum * srcNum;
      else if (mode === 'divide') computed = srcNum === 0 ? undefined : baseNum / srcNum;
      if (computed === undefined) {
        targetSheet.cells.set(key, { t: 'e', v: '#DIV/0!', ...(existing?.s === undefined ? {} : { s: existing.s }) });
      } else {
        targetSheet.cells.set(key, {
          t: 'n',
          v: computed,
          ...(existing?.s === undefined ? {} : { s: existing.s }),
          ...(existing?.z === undefined ? {} : { z: existing.z }),
        });
      }
    }
  }

  return {
    start: dest,
    end: { row: dest.row + outRows - 1, col: dest.col + outCols - 1 },
  };
}

// ---------------------------------------------------------------------------
// Freeze Panes
// ---------------------------------------------------------------------------

/** Freezes rows above and columns to the left of `cellKey`. */
export function freezePanesAt(sheet: SheetModel, cellKey: CellKey): { frozenRows: number; frozenCols: number } {
  const ref = parseCellKey(cellKey);
  if (ref === undefined) return { ...sheet.panes };
  sheet.panes = { frozenRows: ref.row, frozenCols: ref.col };
  delete sheet.splitPanes;
  return { ...sheet.panes };
}

/** Freezes the first row of `sheet`. */
export function freezeTopRow(sheet: SheetModel): { frozenRows: number; frozenCols: number } {
  sheet.panes = { frozenRows: 1, frozenCols: 0 };
  delete sheet.splitPanes;
  return { ...sheet.panes };
}

/** Freezes the first column of `sheet`. */
export function freezeFirstColumn(sheet: SheetModel): { frozenRows: number; frozenCols: number } {
  sheet.panes = { frozenRows: 0, frozenCols: 1 };
  delete sheet.splitPanes;
  return { ...sheet.panes };
}

/** Clears frozen and split panes on `sheet`. */
export function unfreezePanes(sheet: SheetModel): void {
  sheet.panes = { frozenRows: 0, frozenCols: 0 };
  delete sheet.splitPanes;
}

// ---------------------------------------------------------------------------
// Defined Names Manager
// ---------------------------------------------------------------------------

const DEFINED_NAME_RE = /^[A-Za-z_\\][A-Za-z0-9_.\\?]{0,254}$/;
const RESERVED_CELL_REF_RE = /^[A-Za-z]{1,3}\d+$/;

/** Reports whether `name` is a valid Excel defined name. */
export function isValidDefinedName(name: string): boolean {
  const trimmed = name.trim();
  if (!DEFINED_NAME_RE.test(trimmed)) return false;
  if (/^(TRUE|FALSE|R|C|R\d+C\d+)$/i.test(trimmed)) return false;
  if (RESERVED_CELL_REF_RE.test(trimmed)) {
    // Reject cell references up to XFD1048576.
    if (parseCellKey(trimmed) !== undefined) return false;
  }
  return true;
}

/** Lists user-visible defined names (excluding hidden internal `_xlnm.*` names by default). */
export function listDefinedNames(workbook: WorkbookModel, includeHidden = false): DefinedNameModel[] {
  return workbook.definedNames.filter((entry) => includeHidden || entry.hidden !== true);
}

/** Adds or updates a defined name on `workbook`. */
export function upsertDefinedName(workbook: WorkbookModel, entry: DefinedNameModel): DefinedNameModel {
  const name = entry.name.trim();
  if (!isValidDefinedName(name)) throw new Error(`Invalid defined name: ${entry.name}`);
  const refersTo = entry.refersTo.trim().replace(/^=/, '');
  if (refersTo === '') throw new Error('Defined name formula cannot be empty');

  const normalized: DefinedNameModel = {
    name,
    refersTo,
    ...(entry.sheetId === undefined || entry.sheetId === '' ? {} : { sheetId: entry.sheetId }),
    ...(entry.hidden === true ? { hidden: true } : {}),
  };
  const idx = workbook.definedNames.findIndex(
    (item) =>
      item.name.toLocaleLowerCase() === name.toLocaleLowerCase() &&
      (item.sheetId ?? '') === (normalized.sheetId ?? ''),
  );
  if (idx >= 0) workbook.definedNames[idx] = normalized;
  else workbook.definedNames.push(normalized);
  return normalized;
}

/** Removes a defined name matching `(name, sheetId)`. */
export function deleteDefinedName(workbook: WorkbookModel, name: string, sheetId?: string): boolean {
  const before = workbook.definedNames.length;
  workbook.definedNames = workbook.definedNames.filter(
    (item) =>
      !(
        item.name.toLocaleLowerCase() === name.trim().toLocaleLowerCase() &&
        (item.sheetId ?? '') === (sheetId ?? '')
      ),
  );
  return workbook.definedNames.length < before;
}

// ---------------------------------------------------------------------------
// Cell Hyperlinks
// ---------------------------------------------------------------------------

/** Validates a hyperlink target (`http:`, `https:`, `mailto:`, or internal `#Sheet!A1`). */
export function isAllowedHyperlinkTarget(rawTarget: string): boolean {
  const target = rawTarget.trim();
  if (target === '') return false;
  if (target.startsWith('#')) return target.length > 1;
  return /^(https?:\/\/|mailto:)/i.test(target);
}

/** Attaches or updates a hyperlink on `cellKey` (setting optional display text). */
export function setCellHyperlink(
  sheet: SheetModel,
  cellKey: CellKey,
  link: HyperlinkModel,
  displayText?: string,
): CellModel {
  const target = link.target.trim();
  if (!isAllowedHyperlinkTarget(target)) {
    throw new Error(`Unsupported hyperlink target: ${link.target}`);
  }
  const normalizedKey = cellKey.trim().toUpperCase();
  const existing = sheet.cells.get(normalizedKey);
  const label = displayText !== undefined && displayText.trim() !== '' ? displayText.trim() : undefined;
  const next: CellModel =
    existing !== undefined
      ? { ...existing, ...(label === undefined ? {} : { t: 's', v: label }) }
      : { t: 's', v: label ?? target };
  next.l = {
    target,
    ...(link.tooltip !== undefined && link.tooltip.trim() !== '' ? { tooltip: link.tooltip.trim() } : {}),
  };
  setCell(sheet, normalizedKey, next);
  return next;
}

/** Removes a hyperlink from `cellKey` while keeping its value and formatting. */
export function removeCellHyperlink(sheet: SheetModel, cellKey: CellKey): boolean {
  const normalizedKey = cellKey.trim().toUpperCase();
  const existing = sheet.cells.get(normalizedKey);
  if (existing?.l === undefined) return false;
  const copy: CellModel = { ...existing };
  delete copy.l;
  sheet.cells.set(normalizedKey, copy);
  return true;
}

/** Lists all hyperlinks on `sheet`. */
export function listSheetHyperlinks(sheet: SheetModel): Array<{ ref: CellKey; link: HyperlinkModel; text: string }> {
  const items: Array<{ ref: CellKey; link: HyperlinkModel; text: string }> = [];
  for (const [ref, cell] of sheet.cells) {
    if (cell.l !== undefined) {
      items.push({ ref, link: { ...cell.l }, text: cellDisplayText(cell) });
    }
  }
  return items;
}

/** Helper to parse either a range or single cell string into a normalized {@link CellRange}. */
export function parseRangeOrCell(text: string): CellRange | undefined {
  const cleaned = text.trim().replace(/\$/g, '');
  if (cleaned === '') return undefined;
  const range = parseRange(cleaned);
  if (range !== undefined) return normalizeRange(range);
  const cell = parseCellKey(cleaned);
  return cell === undefined ? undefined : { start: cell, end: cell };
}

/** Formats a range cleanly for display. */
export function formatSelectionRange(range: CellRange): string {
  return formatRangeA1(normalizeRange(range));
}
