/**
 * Workbook construction and mutation.
 *
 * Every operation here preserves the model's invariants: at least one visible
 * worksheet, unique names, cells that agree with their declared type, and no
 * style index that the style table does not own. Mutating helpers edit the
 * workbook in place; the UI records the inverse operation for undo.
 */

import {
  formatRangeA1,
  forEachCellInRange,
  normalizeRange,
  parseCellKey,
  toCellKey,
  type CellKey,
  type CellRange,
  type CellRef,
} from './address.js';
import { createStyleTable, internStyle } from './styles.js';
import { cloneChart } from './charts.js';
import { clonePivot } from './pivots.js';
import { cloneTable } from './tables.js';
import { cloneExternalLink } from './external-links.js';
import { clonePageSetup, retargetPrintNames } from './print.js';
import { cloneComment } from './comments.js';
import { cloneDrawing } from './drawings.js';
import type {
  CellModel,
  CellStyleModel,
  DateSystem,
  SheetModel,
  SheetVisibility,
  WorkbookModel,
} from './types.js';
import { isErrorValue, toCellModel } from './values.js';

/** Default column width in Excel character units, matching `<sheetFormatPr>`. */
export const DEFAULT_COLUMN_WIDTH = 8.43;

/** Default row height in points, matching `<sheetFormatPr>`. */
export const DEFAULT_ROW_HEIGHT = 15;

/** Excel's limit on worksheet name length. */
export const MAX_SHEET_NAME_LENGTH = 31;

const INVALID_SHEET_NAME_CHARACTERS = /[\\/?*[\]:]/;

let sheetIdCounter = 0;

/**
 * Allocates an identifier for a worksheet.
 *
 * Identifiers are internal: they survive renames and are never written to the
 * file, which keeps them usable as stable keys for selection and undo.
 *
 * @returns A process-unique identifier.
 */
function nextSheetId(): string {
  sheetIdCounter += 1;
  return `sheet-${sheetIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Tests whether a name is acceptable as a worksheet name.
 *
 * @param name Candidate name.
 * @returns `true` when Excel would accept the name.
 */
export function isValidSheetName(name: string): boolean {
  if (typeof name !== 'string') return false;
  if (name.length === 0 || name.length > MAX_SHEET_NAME_LENGTH) return false;
  if (INVALID_SHEET_NAME_CHARACTERS.test(name)) return false;
  return !name.startsWith("'") && !name.endsWith("'");
}

/**
 * Validates a worksheet name.
 *
 * @param name Candidate name.
 * @throws Error when Excel would reject the name.
 */
export function assertValidSheetName(name: string): void {
  if (isValidSheetName(name)) return;
  if (name.length > MAX_SHEET_NAME_LENGTH) {
    throw new Error(`Worksheet names are limited to ${MAX_SHEET_NAME_LENGTH} characters: "${name}"`);
  }
  if (INVALID_SHEET_NAME_CHARACTERS.test(name)) {
    throw new Error(`Worksheet names cannot contain \\ / ? * [ ] or ": "${name}"`);
  }
  throw new Error(`Invalid worksheet name: "${name}"`);
}

/**
 * Produces a free worksheet name close to a requested one.
 *
 * @param workbook Workbook whose existing names must be avoided.
 * @param base Desired name.
 * @returns `base` when free, otherwise `base (2)`, `base (3)`, … truncated to fit.
 */
export function uniqueSheetName(workbook: WorkbookModel, base: string): string {
  const taken = new Set(workbook.sheets.map((sheet) => sheet.name.toLocaleLowerCase()));
  if (!taken.has(base.toLocaleLowerCase())) return base;
  for (let suffix = 2; ; suffix += 1) {
    const tail = ` (${suffix})`;
    const trimmed = base.slice(0, MAX_SHEET_NAME_LENGTH - tail.length);
    const candidate = `${trimmed}${tail}`;
    if (!taken.has(candidate.toLocaleLowerCase())) return candidate;
  }
}

/**
 * Creates a worksheet with no cells.
 *
 * @param name Worksheet name, validated against Excel's rules.
 * @param options Visibility and identifier overrides.
 * @returns The new worksheet.
 */
export function createSheet(name: string, options: { visibility?: SheetVisibility; id?: string } = {}): SheetModel {
  assertValidSheetName(name);
  return {
    id: options.id ?? nextSheetId(),
    name,
    visibility: options.visibility ?? 'visible',
    cells: new Map(),
    merges: [],
    panes: { frozenRows: 0, frozenCols: 0 },
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenCols: new Set(),
    hiddenRows: new Set(),
    rowLevels: new Map(),
    colLevels: new Map(),
    preservedElements: new Map(),
    defaultColWidth: DEFAULT_COLUMN_WIDTH,
    defaultRowHeight: DEFAULT_ROW_HEIGHT,
  };
}

/**
 * Allocates an identifier for a document.
 *
 * @returns A process-unique identifier.
 */
export function nextWorkbookId(): string {
  sheetIdCounter += 1;
  return `workbook-${sheetIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Creates a workbook holding one empty worksheet.
 *
 * @param options First sheet name and date system; the caller supplies a
 *   localized name, since the model owns no user-visible copy.
 * @returns A new workbook.
 */
export function createEmptyWorkbook(
  options: { firstSheetName?: string; dateSystem?: DateSystem; id?: string } = {},
): WorkbookModel {
  const firstSheet = createSheet(options.firstSheetName ?? 'Sheet1');
  return {
    id: options.id ?? nextWorkbookId(),
    sheets: [firstSheet],
    styles: createStyleTable(),
    dateSystem: options.dateSystem ?? '1900',
    activeSheet: 0,
    definedNames: [],
    props: {},
    preservedParts: new Map(),
    preservedWorkbookElements: new Map(),
  };
}

/**
 * Finds a worksheet by identifier.
 *
 * @param workbook Workbook to search.
 * @param id Worksheet identifier.
 * @returns The worksheet, or `undefined` when absent.
 */
export function getSheet(workbook: WorkbookModel, id: string): SheetModel | undefined {
  return workbook.sheets.find((sheet) => sheet.id === id);
}

/**
 * Finds a worksheet by name, ignoring case as Excel does.
 *
 * @param workbook Workbook to search.
 * @param name Worksheet name.
 * @returns The worksheet, or `undefined` when absent.
 */
export function sheetByName(workbook: WorkbookModel, name: string): SheetModel | undefined {
  const needle = name.toLocaleLowerCase();
  return workbook.sheets.find((sheet) => sheet.name.toLocaleLowerCase() === needle);
}

/**
 * Returns the position of a worksheet.
 *
 * @param workbook Workbook to search.
 * @param id Worksheet identifier.
 * @returns The 0-based index, or `-1` when absent.
 */
export function indexOfSheet(workbook: WorkbookModel, id: string): number {
  return workbook.sheets.findIndex((sheet) => sheet.id === id);
}

/**
 * Appends a worksheet, renaming it when the requested name is taken.
 *
 * @param workbook Workbook to extend.
 * @param baseName Desired worksheet name.
 * @returns The added worksheet.
 */
export function addSheet(workbook: WorkbookModel, baseName = 'Sheet1'): SheetModel {
  const sheet = createSheet(uniqueSheetName(workbook, baseName));
  workbook.sheets.push(sheet);
  return sheet;
}

/**
 * Removes a worksheet.
 *
 * @param workbook Workbook to edit.
 * @param id Worksheet to remove.
 * @returns The removed worksheet.
 * @throws Error when it is the last worksheet, since a workbook cannot be empty.
 */
export function removeSheet(workbook: WorkbookModel, id: string): SheetModel {
  const index = indexOfSheet(workbook, id);
  if (index < 0) throw new Error(`Unknown worksheet: ${id}`);
  if (workbook.sheets.length === 1) throw new Error('A workbook must keep at least one worksheet');
  const [removed] = workbook.sheets.splice(index, 1);
  if (workbook.activeSheet >= workbook.sheets.length) workbook.activeSheet = workbook.sheets.length - 1;
  return removed!;
}

/**
 * Moves a worksheet to a new position.
 *
 * @param workbook Workbook to edit.
 * @param id Worksheet to move.
 * @param targetIndex Destination index, clamped to the sheet list.
 * @throws Error when the worksheet is unknown.
 */
export function moveSheet(workbook: WorkbookModel, id: string, targetIndex: number): void {
  const currentIndex = indexOfSheet(workbook, id);
  if (currentIndex < 0) throw new Error(`Unknown worksheet: ${id}`);
  const bounded = Math.max(0, Math.min(targetIndex, workbook.sheets.length - 1));
  if (bounded === currentIndex) return;
  const [sheet] = workbook.sheets.splice(currentIndex, 1);
  workbook.sheets.splice(bounded, 0, sheet!);
}

/**
 * Renames a worksheet.
 *
 * @param workbook Workbook to edit.
 * @param id Worksheet to rename.
 * @param name New name.
 * @throws Error when the worksheet is unknown, the name is invalid, or another
 *   worksheet already uses it with different casing.
 */
export function renameSheet(workbook: WorkbookModel, id: string, name: string): void {
  const sheet = getSheet(workbook, id);
  if (sheet === undefined) throw new Error(`Unknown worksheet: ${id}`);
  assertValidSheetName(name);
  const clash = sheetByName(workbook, name);
  if (clash !== undefined && clash.id !== id) throw new Error(`A worksheet is already named "${name}"`);
  sheet.name = name;
  // A sheet's print area and titles name it in their formulas.
  retargetPrintNames(workbook, sheet);
}

/**
 * Marks a worksheet as active.
 *
 * @param workbook Workbook to edit.
 * @param id Worksheet to activate.
 * @throws Error when the worksheet is unknown.
 */
export function setActiveSheet(workbook: WorkbookModel, id: string): void {
  const index = indexOfSheet(workbook, id);
  if (index < 0) throw new Error(`Unknown worksheet: ${id}`);
  workbook.activeSheet = index;
}

/**
 * Reads a cell.
 *
 * @param sheet Worksheet to read.
 * @param key A1 cell key.
 * @returns The cell, or `undefined` when the cell is empty.
 */
export function getCell(sheet: SheetModel, key: CellKey): CellModel | undefined {
  return sheet.cells.get(key);
}

/**
 * Reads a cell by coordinate.
 *
 * @param sheet Worksheet to read.
 * @param ref 0-based coordinate.
 * @returns The cell, or `undefined` when the cell is empty.
 */
export function getCellAt(sheet: SheetModel, ref: CellRef): CellModel | undefined {
  return sheet.cells.get(toCellKey(ref));
}

/**
 * Reads the value of a cell without its formatting.
 *
 * @param sheet Worksheet to read.
 * @param key A1 cell key.
 * @returns The stored value, or `undefined` when the cell has none.
 */
export function getCellValue(sheet: SheetModel, key: CellKey): number | string | boolean | undefined {
  return sheet.cells.get(key)?.v;
}

/**
 * Verifies that a cell agrees with its declared type.
 *
 * Called on every write so that an invalid cell can never reach a file: a
 * mistyped value would otherwise surface only when Excel refuses the document.
 *
 * A typed cell may omit its value only when it holds a formula: a formula has no
 * computed value until the engine runs, and the cached value must never be
 * invented.
 *
 * @param key Cell key, used in the error message.
 * @param cell Cell to validate.
 * @throws TypeError when the value does not match the type.
 */
export function validateCell(key: CellKey, cell: CellModel): void {
  const holdsFormula = cell.f !== undefined && cell.f !== '';
  const computed = cell.v !== undefined;
  const missingValue = (expected: string): never => {
    throw new TypeError(`${key}: type "${cell.t}" needs a ${expected} value${holdsFormula ? ' or no value at all' : ''}`);
  };

  switch (cell.t) {
    case 'z':
      if (holdsFormula) throw new TypeError(`${key}: a styled empty cell cannot hold a formula`);
      return;
    case 'n':
    case 'd':
      if (typeof cell.v === 'number') return;
      if (!computed && holdsFormula) return;
      return missingValue('numeric');
    case 's':
      if (typeof cell.v === 'string') return;
      if (!computed && holdsFormula) return;
      return missingValue('string');
    case 'b':
      if (typeof cell.v === 'boolean') return;
      if (!computed && holdsFormula) return;
      return missingValue('boolean');
    case 'e':
      if (isErrorValue(cell.v)) return;
      if (!computed && holdsFormula) return;
      return missingValue('Excel error');
    default:
      throw new TypeError(`${key}: unknown cell type "${String((cell as { t?: unknown }).t)}"`);
  }
}

/**
 * Stores a cell, replacing any previous content.
 *
 * @param sheet Worksheet to edit.
 * @param key A1 cell key.
 * @param cell Cell to store.
 * @throws Error when the key is not a valid address or the cell is inconsistent.
 */
export function setCell(sheet: SheetModel, key: CellKey, cell: CellModel): void {
  if (parseCellKey(key) === undefined) throw new Error(`Invalid cell address: ${key}`);
  validateCell(key, cell);
  sheet.cells.set(key, cell);
}

/**
 * Stores a JavaScript value in a cell, replacing any previous content.
 *
 * @param sheet Worksheet to edit.
 * @param key A1 cell key.
 * @param value Value to store; `null` and `undefined` clear the cell.
 * @param options Number format and style index applied to the new cell.
 */
export function setCellValue(
  sheet: SheetModel,
  key: CellKey,
  value: unknown,
  options: { z?: string; s?: number } = {},
): void {
  const cell = toCellModel(value, options);
  if (cell === undefined) {
    deleteCell(sheet, key);
    return;
  }
  setCell(sheet, key, cell);
}

/**
 * Stores a formula, keeping the cell's formatting.
 *
 * The cached value and cached display text are dropped: they describe the
 * previous formula and must never be written back as if they were current.
 *
 * @param sheet Worksheet to edit.
 * @param key A1 cell key.
 * @param formula Formula text, with or without its leading `=`.
 * @param options Number format and style index applied to the new cell.
 * @throws Error when the formula is empty after normalization.
 */
export function setFormula(
  sheet: SheetModel,
  key: CellKey,
  formula: string,
  options: { z?: string; s?: number } = {},
): void {
  const normalized = formula.startsWith('=') ? formula.slice(1) : formula;
  if (normalized.trim() === '') throw new Error(`Empty formula for ${key}`);
  const previous = sheet.cells.get(key);
  const cell: CellModel = { t: previous?.t === 'z' || previous === undefined ? 'n' : previous.t, f: normalized };
  const style = options.s ?? previous?.s;
  const format = options.z ?? previous?.z;
  if (style !== undefined) cell.s = style;
  if (format !== undefined) cell.z = format;
  setCell(sheet, key, cell);
}

/**
 * Removes a cell.
 *
 * @param sheet Worksheet to edit.
 * @param key A1 cell key.
 */
export function deleteCell(sheet: SheetModel, key: CellKey): void {
  sheet.cells.delete(key);
}

/**
 * Removes every cell of a range, leaving formats removed with them.
 *
 * @param sheet Worksheet to edit.
 * @param range Range to clear.
 */
export function clearRange(sheet: SheetModel, range: CellRange): void {
  forEachCellInRange(range, (ref) => {
    sheet.cells.delete(toCellKey(ref));
  });
}

/**
 * Computes the smallest range covering every used cell.
 *
 * @param sheet Worksheet to measure.
 * @returns The used range, or `undefined` when the worksheet holds no cell.
 */
export function getUsedRange(sheet: SheetModel): CellRange | undefined {
  let minRow = Number.POSITIVE_INFINITY;
  let minCol = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  let maxCol = -1;
  for (const key of sheet.cells.keys()) {
    const ref = parseCellKey(key);
    if (ref === undefined) continue;
    minRow = Math.min(minRow, ref.row);
    minCol = Math.min(minCol, ref.col);
    maxRow = Math.max(maxRow, ref.row);
    maxCol = Math.max(maxCol, ref.col);
  }
  if (maxRow < 0) return undefined;
  return { start: { row: minRow, col: minCol }, end: { row: maxRow, col: maxCol } };
}

/**
 * Applies a style to every cell of a range, materializing the blank cells it
 * covers.
 *
 * Excel keeps a formatted empty cell in the file, so the model must keep it too;
 * that is what the `z` cell type is for. Cells whose style becomes empty again
 * are removed, so that clearing a format leaves no residue.
 *
 * @param workbook Workbook owning the style table.
 * @param sheet Worksheet to edit.
 * @param range Range receiving the style.
 * @param style Style to apply; `null` clears the style instead.
 * @returns The style index applied, or `undefined` when the style was cleared.
 */
export function applyStyleToRange(
  workbook: WorkbookModel,
  sheet: SheetModel,
  range: CellRange,
  style: CellStyleModel | null,
): number | undefined {
  const styleIndex = style === null ? undefined : internStyle(workbook.styles, style);
  forEachCellInRange(range, (ref) => {
    const key = toCellKey(ref);
    const existing = sheet.cells.get(key);
    if (existing === undefined) {
      if (styleIndex !== undefined) sheet.cells.set(key, { t: 'z', s: styleIndex });
      return;
    }
    if (styleIndex === undefined) delete existing.s;
    else existing.s = styleIndex;
    if (existing.t === 'z' && existing.s === undefined) sheet.cells.delete(key);
  });
  return styleIndex;
}

/**
 * Writes a rectangular block of values, as a paste or a CSV import would.
 *
 * @param sheet Worksheet to edit.
 * @param origin Top-left coordinate of the block.
 * @param rows Row-major values; `null` entries clear their cell.
 * @returns The range that was written.
 * @throws Error when `rows` is empty.
 */
export function writeRows(sheet: SheetModel, origin: CellRef, rows: readonly (readonly unknown[])[]): CellRange {
  if (rows.length === 0) throw new Error('writeRows needs at least one row');
  let width = 0;
  for (const row of rows) width = Math.max(width, row.length);
  for (let rowOffset = 0; rowOffset < rows.length; rowOffset += 1) {
    const row = rows[rowOffset]!;
    for (let colOffset = 0; colOffset < row.length; colOffset += 1) {
      const key = toCellKey({ row: origin.row + rowOffset, col: origin.col + colOffset });
      setCellValue(sheet, key, row[colOffset] ?? null);
    }
  }
  const end = { row: origin.row + rows.length - 1, col: origin.col + Math.max(width, 1) - 1 };
  return normalizeRange({ start: origin, end });
}

/**
 * Copies a workbook so that later edits cannot reach the original.
 *
 * @param workbook Workbook to copy.
 * @returns A structurally independent copy.
 */
export function cloneWorkbook(workbook: WorkbookModel): WorkbookModel {
  const sheets = workbook.sheets.map((sheet) => {
    const copy: SheetModel = {
      ...sheet,
      cells: new Map(),
      merges: sheet.merges.map((merge) => normalizeRange(merge)),
      panes: { ...sheet.panes },
      colWidths: new Map(sheet.colWidths),
      rowHeights: new Map(sheet.rowHeights),
      hiddenCols: new Set(sheet.hiddenCols),
      hiddenRows: new Set(sheet.hiddenRows),
      rowLevels: new Map(sheet.rowLevels),
      colLevels: new Map(sheet.colLevels),
      preservedElements: new Map([...sheet.preservedElements].map(([name, parts]) => [name, [...parts]])),
    };
    if (sheet.autoFilter !== undefined) copy.autoFilter = normalizeRange(sheet.autoFilter);
    if (sheet.preservedRelationships !== undefined) {
      copy.preservedRelationships = sheet.preservedRelationships.map((entry) => ({ ...entry }));
    }
    if (sheet.charts !== undefined) {
      copy.charts = sheet.charts.map((chart) => cloneChart(chart));
    }
    if (sheet.pivots !== undefined) {
      copy.pivots = sheet.pivots.map((pivot) => clonePivot(pivot));
    }
    if (sheet.tables !== undefined) {
      copy.tables = sheet.tables.map((table) => cloneTable(table));
    }
    if (sheet.comments !== undefined) {
      copy.comments = sheet.comments.map((comment) => cloneComment(comment));
    }
    if (sheet.drawings !== undefined) {
      copy.drawings = sheet.drawings.map((drawing) => cloneDrawing(drawing));
    }
    if (sheet.pageSetup !== undefined) copy.pageSetup = clonePageSetup(sheet.pageSetup);
    for (const [key, cell] of sheet.cells) {
      const cellCopy: CellModel = { ...cell };
      if (cell.l !== undefined) cellCopy.l = { ...cell.l };
      copy.cells.set(key, cellCopy);
    }
    return copy;
  });
  return {
    id: workbook.id,
    sheets,
    styles: {
      cellXfs: workbook.styles.cellXfs.map((style) => ({ ...style })),
      preservedElements: new Map([...workbook.styles.preservedElements].map(([name, parts]) => [name, [...parts]])),
    },
    dateSystem: workbook.dateSystem,
    activeSheet: workbook.activeSheet,
    definedNames: workbook.definedNames.map((name) => ({ ...name })),
    props: { ...workbook.props },
    ...(workbook.themePalette === undefined ? {} : { themePalette: [...workbook.themePalette] }),
    // The bytes are shared rather than copied: a clone is a snapshot of the same
    // document, and duplicating a chart on every keystroke would cost far more
    // than it protects. Nothing in the application mutates a preserved part.
    preservedParts: new Map(workbook.preservedParts),
    ...(workbook.preservedContentTypes === undefined
      ? {}
      : { preservedContentTypes: workbook.preservedContentTypes }),
    preservedWorkbookElements: new Map(
      [...workbook.preservedWorkbookElements].map(([name, parts]) => [name, [...parts]]),
    ),
    ...(workbook.preservedWorkbookRelationships === undefined
      ? {}
      : { preservedWorkbookRelationships: workbook.preservedWorkbookRelationships.map((entry) => ({ ...entry })) }),
    ...(workbook.externalLinks === undefined
      ? {}
      : { externalLinks: workbook.externalLinks.map((link) => cloneExternalLink(link)) }),
    // A query is plain data; a structured copy is exact (and `queries.ts` imports this file).
    ...(workbook.queries === undefined ? {} : { queries: structuredClone(workbook.queries) }),
  };
}

/**
 * Describes a range for logs and UI copy.
 *
 * @param sheet Worksheet owning the range.
 * @param range Range to describe.
 * @returns Text such as `Feuil1!A1:B7`.
 */
export function describeRange(sheet: SheetModel, range: CellRange): string {
  return `${sheet.name}!${formatRangeA1(range)}`;
}
