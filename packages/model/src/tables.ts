/**
 * Structured-table helpers that do not depend on OOXML.
 *
 * Creating a table from a range, keeping its header and totals cells coherent,
 * resizing it, and resolving structured references (`Table1[Sales]`) to A1 live
 * here so the grid and the file layer share one definition of what a table is.
 */

import {
  MAX_ROW_INDEX,
  columnIndexToName,
  forEachCellInRange,
  formatRangeA1,
  normalizeRange,
  parseCellKey,
  parseRange,
  quoteSheetName,
  rangeContains,
  toCellKey,
  type CellRange,
} from './address.js';
import type {
  CellModel,
  SheetModel,
  TableColumnModel,
  TableModel,
  TableTotalsFunction,
  WorkbookModel,
} from './types.js';
import { cellDisplayText, cellNumericValue } from './values.js';

let tableIdCounter = 0;

/** Style a table gets when none is asked for, as Excel's own default. */
export const DEFAULT_TABLE_STYLE = 'TableStyleMedium2';

/** Totals functions the application can write, in the order a menu would list them. */
export const TABLE_TOTALS_FUNCTIONS: readonly TableTotalsFunction[] = [
  'none',
  'sum',
  'min',
  'max',
  'average',
  'count',
  'countNums',
  'stdDev',
  'var',
  'custom',
];

/** `SUBTOTAL` function numbers (ignoring hidden rows) for each totals function. */
const SUBTOTAL_CODES: Record<Exclude<TableTotalsFunction, 'none' | 'custom'>, number> = {
  average: 101,
  countNums: 102,
  count: 103,
  max: 104,
  min: 105,
  stdDev: 107,
  sum: 109,
  var: 110,
};

/**
 * Allocates a table identifier unique for this process.
 *
 * @returns A fresh id.
 */
export function nextTableId(): string {
  tableIdCounter += 1;
  return `table-${tableIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Copies a table so later edits cannot reach the original.
 *
 * @param table Table to copy.
 * @returns A structurally independent copy.
 */
export function cloneTable(table: TableModel): TableModel {
  return { ...table, columns: table.columns.map((column) => ({ ...column })) };
}

/**
 * Tells whether a name can be a table name.
 *
 * Excel's rules: letters, digits, underscores, periods and backslashes, starting
 * with a letter, underscore or backslash, no spaces, not a cell address (`A1`,
 * `R1C1`) and not the single letters `C` or `R`.
 *
 * @param name Candidate name.
 * @returns `true` when Excel accepts it.
 */
export function isValidTableName(name: string): boolean {
  if (name.length === 0 || name.length > 255) return false;
  if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) return false;
  if (/^[A-Za-z]{1,3}\d+$/.test(name)) return false;
  if (/^[Rr](\d+)?([Cc](\d+)?)?$|^[Cc](\d+)?$/.test(name)) return false;
  return true;
}

/**
 * Lists every table name already taken in a workbook, lower-cased.
 *
 * Table names live in the same namespace as defined names and compare without
 * regard to case.
 *
 * @param workbook Workbook to scan.
 * @returns The taken names.
 */
function takenNames(workbook: WorkbookModel): Set<string> {
  const names = new Set<string>();
  for (const sheet of workbook.sheets) {
    for (const table of sheet.tables ?? []) names.add(table.name.toLowerCase());
  }
  for (const defined of workbook.definedNames) names.add(defined.name.toLowerCase());
  return names;
}

/**
 * Picks a table name no table or defined name uses yet.
 *
 * @param workbook Workbook the table will live in.
 * @param base Preferred name; `Table1`, `Table2`… when absent.
 * @returns A valid, free name.
 */
export function uniqueTableName(workbook: WorkbookModel, base = 'Table1'): string {
  const taken = takenNames(workbook);
  const stem = isValidTableName(base) ? base : 'Table1';
  if (!taken.has(stem.toLowerCase())) return stem;
  const stripped = stem.replace(/\d+$/, '');
  const root = stripped === '' ? 'Table' : stripped;
  for (let suffix = 2; ; suffix += 1) {
    const tail = String(suffix);
    let candidate = `${root.slice(0, 255 - tail.length)}${tail}`;
    if (!isValidTableName(candidate)) {
      const sepTail = `_${tail}`;
      candidate = `${root.slice(0, 255 - sepTail.length)}${sepTail}`;
    }
    if (isValidTableName(candidate) && !taken.has(candidate.toLowerCase())) {
      return candidate;
    }
  }
}

/**
 * Finds a table by name anywhere in a workbook.
 *
 * @param workbook Workbook to search.
 * @param name Table name, case-insensitive.
 * @returns The table and the sheet that holds it, or `undefined`.
 */
export function findTableByName(
  workbook: WorkbookModel,
  name: string,
): { sheet: SheetModel; table: TableModel } | undefined {
  const wanted = name.toLowerCase();
  for (const sheet of workbook.sheets) {
    for (const table of sheet.tables ?? []) {
      if (table.name.toLowerCase() === wanted) return { sheet, table };
    }
  }
  return undefined;
}

/**
 * Finds the table that covers a cell.
 *
 * @param sheet Worksheet to search.
 * @param key A1 cell key.
 * @returns The table, or `undefined` when the cell is outside every table.
 */
export function tableAt(sheet: SheetModel, key: string): TableModel | undefined {
  const ref = parseCellKey(key);
  if (ref === undefined) return undefined;
  return (sheet.tables ?? []).find((table) => {
    const range = parseRange(table.ref);
    return range !== undefined && rangeContains(range, ref);
  });
}

/**
 * Parses the range of a table.
 *
 * @param table Table to read.
 * @returns The range of the whole table.
 * @throws Error when `ref` is not a range.
 */
export function tableRange(table: TableModel): CellRange {
  const range = parseRange(table.ref);
  if (range === undefined) throw new Error(`Table ${table.name} has an invalid range: ${table.ref}`);
  return normalizeRange(range);
}

/**
 * Computes the rows a table holds, by role.
 *
 * @param table Table to measure.
 * @returns First and last data row, plus the header and totals rows when present.
 */
export function tableRows(table: TableModel): {
  header: number | undefined;
  dataStart: number;
  dataEnd: number;
  totals: number | undefined;
} {
  const range = tableRange(table);
  const header = table.headerRow ? range.start.row : undefined;
  const totals = table.totalsRow ? range.end.row : undefined;
  return {
    header,
    dataStart: range.start.row + (table.headerRow ? 1 : 0),
    dataEnd: range.end.row - (table.totalsRow ? 1 : 0),
    totals,
  };
}

/**
 * Tells whether two ranges share a cell.
 *
 * @param left First range.
 * @param right Second range.
 * @returns `true` when they intersect.
 */
function intersects(left: CellRange, right: CellRange): boolean {
  const a = normalizeRange(left);
  const b = normalizeRange(right);
  return (
    a.start.row <= b.end.row &&
    b.start.row <= a.end.row &&
    a.start.col <= b.end.col &&
    b.start.col <= a.end.col
  );
}

/**
 * Reads the text of a header cell the way Excel names a column from it.
 *
 * @param cell Header cell, if any.
 * @returns The trimmed text, or an empty string.
 */
function headerText(cell: CellModel | undefined): string {
  if (cell === undefined || cell.t === 'z') return '';
  return cellDisplayText(cell).trim();
}

/**
 * Makes column names unique the way Excel does: a clash gets the next free number.
 *
 * @param names Candidate names, in column order; empty ones become `ColumnN`.
 * @returns Unique, non-empty names.
 */
export function uniqueColumnNames(names: readonly string[]): string[] {
  const used = new Set<string>();
  return names.map((raw, index) => {
    const base = raw.trim() === '' ? `Column${index + 1}` : raw.trim();
    let name = base;
    let suffix = 2;
    while (used.has(name.toLowerCase())) {
      name = `${base}${suffix}`;
      suffix += 1;
    }
    used.add(name.toLowerCase());
    return name;
  });
}

/**
 * Builds a table ready to add to a sheet.
 *
 * Nothing is written to the sheet: column names come from the header cells and
 * the totals row is only described. {@link addTable} makes the cells agree.
 *
 * @param workbook Workbook that owns the table-name space.
 * @param sheet Worksheet that will hold the table.
 * @param options Range, optional name and style, header and totals rows.
 * @returns The new table model.
 * @throws Error when the range is invalid, overlaps another table or a merge, or the name is taken.
 */
export function createTable(
  workbook: WorkbookModel,
  sheet: SheetModel,
  options: {
    range: CellRange | string;
    name?: string;
    headerRow?: boolean;
    totalsRow?: boolean;
    styleName?: string;
    showFirstColumn?: boolean;
    showLastColumn?: boolean;
    showRowStripes?: boolean;
    showColumnStripes?: boolean;
    autoFilter?: boolean;
    /** Totals functions by column name. */
    totals?: Record<string, TableTotalsFunction>;
  },
): TableModel {
  const parsed = typeof options.range === 'string' ? parseRange(options.range) : options.range;
  if (parsed === undefined) throw new Error('A table needs a range');
  const range = normalizeRange(parsed);
  const headerRow = options.headerRow ?? true;
  const totalsRow = options.totalsRow ?? false;
  const rowCount = range.end.row - range.start.row + 1;
  const minimum = (headerRow ? 1 : 0) + 1 + (totalsRow ? 1 : 0);
  if (rowCount < minimum) {
    throw new Error(
      totalsRow || headerRow
        ? 'A table needs a header row, at least one data row, and room for the totals row when it has one'
        : 'A table needs at least one row',
    );
  }

  for (const other of sheet.tables ?? []) {
    if (intersects(tableRange(other), range)) throw new Error(`The range overlaps table ${other.name}`);
  }
  for (const merge of sheet.merges) {
    if (intersects(merge, range)) throw new Error('A table cannot cover merged cells');
  }

  let name = options.name;
  if (name === undefined || name.trim() === '') {
    name = uniqueTableName(workbook);
  } else {
    if (!isValidTableName(name)) throw new Error(`Invalid table name: ${name}`);
    if (takenNames(workbook).has(name.toLowerCase())) throw new Error(`The name ${name} is already used`);
  }

  const names: string[] = [];
  for (let col = range.start.col; col <= range.end.col; col += 1) {
    names.push(
      headerRow ? headerText(sheet.cells.get(toCellKey({ row: range.start.row, col }))) : '',
    );
  }
  const columnNames = uniqueColumnNames(names);

  const columns: TableColumnModel[] = columnNames.map((columnName) => ({ name: columnName }));
  if (totalsRow) {
    const lastIndex = columns.length - 1;
    columns.forEach((column, index) => {
      const asked = options.totals?.[column.name];
      if (asked !== undefined && asked !== 'none') {
        column.totalsRowFunction = asked;
      } else if (asked === undefined && index === 0) {
        column.totalsRowLabel = 'Total';
      } else if (
        asked === undefined &&
        index === lastIndex &&
        columnHoldsNumbers(sheet, range, headerRow, totalsRow, index)
      ) {
        column.totalsRowFunction = 'sum';
      }
    });
  }

  return {
    id: nextTableId(),
    name,
    ref: formatRangeA1(range),
    columns,
    headerRow,
    totalsRow,
    styleName: options.styleName ?? DEFAULT_TABLE_STYLE,
    ...(options.showFirstColumn === undefined ? {} : { showFirstColumn: options.showFirstColumn }),
    ...(options.showLastColumn === undefined ? {} : { showLastColumn: options.showLastColumn }),
    showRowStripes: options.showRowStripes ?? true,
    ...(options.showColumnStripes === undefined ? {} : { showColumnStripes: options.showColumnStripes }),
    ...(options.autoFilter === undefined ? {} : { autoFilter: options.autoFilter }),
  };
}

/**
 * Tells whether a column of a range holds at least one number below the header.
 *
 * @param sheet Worksheet to read.
 * @param range Whole range of the table.
 * @param headerRow Whether the first row is a header.
 * @param totalsRow Whether the last row is reserved for totals.
 * @param index Column offset inside the range.
 * @returns `true` when a numeric cell exists.
 */
function columnHoldsNumbers(
  sheet: SheetModel,
  range: CellRange,
  headerRow: boolean,
  totalsRow: boolean,
  index: number,
): boolean {
  const first = range.start.row + (headerRow ? 1 : 0);
  const last = range.end.row - (totalsRow ? 1 : 0);
  for (let row = first; row <= last; row += 1) {
    const cell = sheet.cells.get(toCellKey({ row, col: range.start.col + index }));
    if (cellNumericValue(cell) !== undefined) return true;
  }
  return false;
}

/**
 * Builds the A1 formula the totals row writes for a column.
 *
 * Written as `SUBTOTAL` over an A1 range rather than as a structured reference:
 * the grid's formula engine does not read `Table1[Col]`, and Excel accepts both.
 *
 * @param table Table that owns the column.
 * @param index Column offset.
 * @returns The formula without `=`, or `undefined` when the column states none.
 */
export function totalsFormulaFor(table: TableModel, index: number): string | undefined {
  const column = table.columns[index];
  if (column === undefined) return undefined;
  const fn = column.totalsRowFunction ?? 'none';
  if (fn === 'none') return undefined;
  if (fn === 'custom') {
    const formula = column.totalsRowFormula?.replace(/^=/, '').trim();
    return formula === undefined || formula === '' ? undefined : formula;
  }
  const range = tableRange(table);
  const { dataStart, dataEnd } = tableRows(table);
  const col = columnIndexToName(range.start.col + index);
  return `SUBTOTAL(${SUBTOTAL_CODES[fn]},${col}${dataStart + 1}:${col}${dataEnd + 1})`;
}

/**
 * Makes the cells under a table agree with its model.
 *
 * Excel repairs a file whose header cells differ from the column names, so the
 * header row is written as text. The totals row gets its labels and formulas.
 *
 * @param sheet Worksheet that holds the table.
 * @param table Table to bring into line.
 */
function preserveCellFormatting(cell: CellModel, previous: CellModel | undefined): void {
  if (previous?.s !== undefined) cell.s = previous.s;
  if (previous?.z !== undefined) cell.z = previous.z;
  if (previous?.l !== undefined) cell.l = { ...previous.l };
}

export function syncTableCells(sheet: SheetModel, table: TableModel): void {
  const range = tableRange(table);
  const { header, totals } = tableRows(table);
  table.columns.forEach((column, index) => {
    const col = range.start.col + index;
    if (header !== undefined) {
      const key = toCellKey({ row: header, col });
      const previous = sheet.cells.get(key);
      const cell: CellModel = { t: 's', v: column.name };
      preserveCellFormatting(cell, previous);
      sheet.cells.set(key, cell);
    }
    if (totals !== undefined) {
      const key = toCellKey({ row: totals, col });
      const previous = sheet.cells.get(key);
      const formula = totalsFormulaFor(table, index);
      if (formula !== undefined) {
        const cell: CellModel = { t: 'n', f: formula };
        preserveCellFormatting(cell, previous);
        sheet.cells.set(key, cell);
      } else if (column.totalsRowLabel !== undefined) {
        const cell: CellModel = { t: 's', v: column.totalsRowLabel };
        preserveCellFormatting(cell, previous);
        sheet.cells.set(key, cell);
      } else if (
        previous !== undefined &&
        (column.totalsRowFunction === 'none' || (previous.f !== undefined && /^SUBTOTAL\(/i.test(previous.f.trim())))
      ) {
        if (previous.s !== undefined || previous.z !== undefined || previous.l !== undefined) {
          const empty: CellModel = { t: 'z' };
          preserveCellFormatting(empty, previous);
          sheet.cells.set(key, empty);
        } else {
          sheet.cells.delete(key);
        }
      }
    }
  });
}

/**
 * Adds a table to a worksheet and writes its header and totals cells.
 *
 * The sheet-level auto-filter is dropped when it overlaps the table: a range
 * cannot carry both, and Excel moves the filter into the table the same way.
 *
 * @param sheet Worksheet to edit.
 * @param table Table to append.
 */
export function addTable(sheet: SheetModel, table: TableModel): void {
  if (sheet.tables === undefined) sheet.tables = [];
  sheet.tables.push(table);
  syncTableCells(sheet, table);
  if (sheet.autoFilter !== undefined && intersects(sheet.autoFilter, tableRange(table))) {
    delete sheet.autoFilter;
  }
}

/**
 * Creates a table and adds it in one step.
 *
 * @param workbook Workbook that owns the table-name space.
 * @param sheet Worksheet to edit.
 * @param options Same options as {@link createTable}.
 * @returns The table that was added.
 */
export function insertTable(
  workbook: WorkbookModel,
  sheet: SheetModel,
  options: Parameters<typeof createTable>[2],
): TableModel {
  const table = createTable(workbook, sheet, options);
  addTable(sheet, table);
  return table;
}

/**
 * Replaces a table on a worksheet by id and re-syncs its cells.
 *
 * @param sheet Worksheet to edit.
 * @param table Table that replaces the previous one with the same id.
 * @returns `true` when a table was replaced.
 */
export function updateTable(sheet: SheetModel, table: TableModel): boolean {
  if (sheet.tables === undefined) return false;
  const index = sheet.tables.findIndex((entry) => entry.id === table.id);
  if (index < 0) return false;
  sheet.tables[index] = table;
  syncTableCells(sheet, table);
  return true;
}

/**
 * Removes a table by id.
 *
 * The cells stay: removing a table converts it back to a plain range, which is
 * what Excel's "Convert to Range" does.
 *
 * @param sheet Worksheet to edit.
 * @param tableId Identity of the table to drop.
 * @returns `true` when a table was removed.
 */
export function removeTable(sheet: SheetModel, tableId: string): boolean {
  if (sheet.tables === undefined) return false;
  const next = sheet.tables.filter((entry) => entry.id !== tableId);
  if (next.length === sheet.tables.length) return false;
  sheet.tables = next.length === 0 ? undefined : next;
  return true;
}

/**
 * Rewrites structured references targeting `oldName` inside formula text to `newName`,
 * leaving string literals, quoted sheet names, and external references untouched.
 */
function rewriteTableNameInFormula(formula: string, oldName: string, newName: string): string {
  if (oldName === newName) return formula;
  const oldLower = oldName.toLowerCase();
  let output = '';
  let index = 0;
  while (index < formula.length) {
    const char = formula[index]!;
    if (char === '"') {
      let end = index + 1;
      while (end < formula.length) {
        if (formula[end] === '"') {
          if (formula[end + 1] === '"') end += 2;
          else break;
        } else end += 1;
      }
      output += formula.slice(index, Math.min(end + 1, formula.length));
      index = end + 1;
      continue;
    }
    if (char === "'") {
      let end = index + 1;
      while (end < formula.length) {
        if (formula[end] === "'") {
          if (formula[end + 1] === "'") end += 2;
          else break;
        } else end += 1;
      }
      output += formula.slice(index, Math.min(end + 1, formula.length));
      index = end + 1;
      continue;
    }
    if (char === '[') {
      const nameMatch = /[\p{L}\p{N}_.\\]+$/u.exec(output);
      const matchedName = nameMatch?.[0] ?? '';
      let depth = 0;
      let end = index;
      while (end < formula.length) {
        const current = formula[end]!;
        if (current === "'") {
          end += 2;
          continue;
        }
        if (current === '[') depth += 1;
        if (current === ']') {
          depth -= 1;
          if (depth === 0) break;
        }
        end += 1;
      }
      if (depth === 0 && end < formula.length && matchedName !== '') {
        const beforeName = output.slice(0, output.length - matchedName.length);
        const precededByExternal = beforeName.endsWith(']') || /(?:'\[[^\]]+\][^']*'|\[[^\]]+\][\p{L}\p{N}_.]*)!$/u.test(beforeName);
        if (!precededByExternal && matchedName.toLowerCase() === oldLower) {
          output = beforeName + newName + formula.slice(index, end + 1);
          index = end + 1;
          continue;
        }
        output += formula.slice(index, end + 1);
        index = end + 1;
        continue;
      }
    }
    output += char;
    index += 1;
  }
  return output;
}

/**
 * Renames a table and updates structured references to it in workbook formulas.
 *
 * @param workbook Workbook that owns the name space.
 * @param table Table to rename.
 * @param name New name.
 * @throws Error when the name is invalid or already used by another table or defined name.
 */
export function renameTable(workbook: WorkbookModel, table: TableModel, name: string): void {
  if (!isValidTableName(name)) throw new Error(`Invalid table name: ${name}`);
  const taken = takenNames(workbook);
  taken.delete(table.name.toLowerCase());
  if (taken.has(name.toLowerCase())) throw new Error(`The name ${name} is already used`);
  const previousName = table.name;
  table.name = name;
  if (previousName === name) return;
  for (const sheet of workbook.sheets) {
    for (const cell of sheet.cells.values()) {
      if (cell.f !== undefined) {
        cell.f = rewriteTableNameInFormula(cell.f, previousName, name);
      }
    }
  }
  for (const defined of workbook.definedNames) {
    defined.refersTo = rewriteTableNameInFormula(defined.refersTo, previousName, name);
  }
}

/**
 * Resizes a table, keeping its top-left corner.
 *
 * New columns are named from their header cell, or `ColumnN`; dropped columns go
 * with their totals settings. The cells outside the new range are left alone.
 *
 * @param sheet Worksheet that holds the table.
 * @param table Table to resize.
 * @param bottomRight New bottom-right corner, as an A1 key.
 * @throws Error when the corner is invalid, precedes the top-left corner, would
 *   shrink below the minimum, or overlaps another table or a merge.
 */
export function resizeTable(sheet: SheetModel, table: TableModel, bottomRight: string): void {
  const corner = parseCellKey(bottomRight);
  if (corner === undefined) throw new Error(`Invalid cell address: ${bottomRight}`);
  const old = tableRange(table);
  if (corner.row < old.start.row || corner.col < old.start.col) {
    throw new Error('The bottom-right corner cannot precede the table top-left corner');
  }
  const next: CellRange = { start: old.start, end: corner };
  const minimum = (table.headerRow ? 1 : 0) + 1 + (table.totalsRow ? 1 : 0);
  if (next.end.row - next.start.row + 1 < minimum) throw new Error('The table would have no data row');
  for (const other of sheet.tables ?? []) {
    if (other.id !== table.id && intersects(tableRange(other), next)) {
      throw new Error(`The range overlaps table ${other.name}`);
    }
  }
  for (const merge of sheet.merges) {
    if (intersects(merge, next)) throw new Error('A table cannot cover merged cells');
  }
  const width = next.end.col - next.start.col + 1;
  const names = table.columns.slice(0, width).map((column) => column.name);
  while (names.length < width) {
    const col = next.start.col + names.length;
    names.push(
      table.headerRow ? headerText(sheet.cells.get(toCellKey({ row: next.start.row, col }))) : '',
    );
  }
  const columns = uniqueColumnNames(names).map((name, index) => ({
    ...(table.columns[index] ?? {}),
    name,
  }));
  const wasTotals = tableRows(table).totals;
  table.columns = columns;
  table.ref = formatRangeA1(next);
  // A totals row that moved leaves its old cells behind; clear them.
  if (wasTotals !== undefined && wasTotals !== tableRows(table).totals) {
    for (let col = old.start.col; col <= old.end.col; col += 1) sheet.cells.delete(toCellKey({ row: wasTotals, col }));
  }
  syncTableCells(sheet, table);
}

/**
 * Turns the totals row on or off, extending or shrinking the table by one row.
 *
 * @param sheet Worksheet that holds the table.
 * @param table Table to edit.
 * @param enabled Whether the table should have a totals row.
 * @param functions Totals functions by column name, used when enabling.
 * @throws Error when the row below exceeds the sheet limit, is not empty, or
 *   overlaps another table or a merge.
 */
export function setTableTotals(
  sheet: SheetModel,
  table: TableModel,
  enabled: boolean,
  functions: Record<string, TableTotalsFunction> = {},
): void {
  if (enabled === table.totalsRow) return;
  const range = tableRange(table);
  if (enabled) {
    const row = range.end.row + 1;
    if (row > MAX_ROW_INDEX) throw new Error('The totals row would exceed the worksheet row limit');
    const nextRange: CellRange = { start: range.start, end: { row, col: range.end.col } };
    for (const other of sheet.tables ?? []) {
      if (other.id !== table.id && intersects(tableRange(other), nextRange)) {
        throw new Error(`The range overlaps table ${other.name}`);
      }
    }
    for (const merge of sheet.merges) {
      if (intersects(merge, nextRange)) throw new Error('A table cannot cover merged cells');
    }
    for (let col = range.start.col; col <= range.end.col; col += 1) {
      if (sheet.cells.has(toCellKey({ row, col }))) throw new Error('The row below the table is not empty');
    }
    table.totalsRow = true;
    table.ref = formatRangeA1(nextRange);
    const last = table.columns.length - 1;
    table.columns.forEach((column, index) => {
      delete column.totalsRowFunction;
      delete column.totalsRowLabel;
      delete column.totalsRowFormula;
      const asked = functions[column.name];
      if (asked !== undefined && asked !== 'none') column.totalsRowFunction = asked;
      else if (asked === undefined && index === 0) column.totalsRowLabel = 'Total';
      else if (asked === undefined && index === last) {
        const { dataStart, dataEnd } = tableRows(table);
        let numeric = false;
        forEachCellInRange(
          { start: { row: dataStart, col: range.start.col + index }, end: { row: dataEnd, col: range.start.col + index } },
          (ref) => {
            if (cellNumericValue(sheet.cells.get(toCellKey(ref))) !== undefined) {
              numeric = true;
              return false;
            }
            return undefined;
          },
        );
        if (numeric) column.totalsRowFunction = 'sum';
      }
    });
    syncTableCells(sheet, table);
    return;
  }
  const row = range.end.row;
  for (let col = range.start.col; col <= range.end.col; col += 1) sheet.cells.delete(toCellKey({ row, col }));
  table.totalsRow = false;
  table.ref = formatRangeA1({ start: range.start, end: { row: row - 1, col: range.end.col } });
  for (const column of table.columns) {
    delete column.totalsRowFunction;
    delete column.totalsRowLabel;
    delete column.totalsRowFormula;
  }
}

/** Where a structured reference is evaluated, for `[@Col]` and `[#This Row]`. */
export interface StructuredReferenceContext {
  /** Worksheet that holds the formula. */
  sheet?: SheetModel;
  /** 0-based row of the formula's cell. */
  row?: number;
  /** 0-based column of the formula's cell. */
  col?: number;
}

/**
 * Removes the `'` escapes structured references put before special characters.
 *
 * @param text Column specifier as written in a formula.
 * @returns The column name.
 */
function unescapeSpecifier(text: string): string {
  return text.replace(/'(.)/g, '$1');
}

const KNOWN_STRUCTURED_SECTIONS: ReadonlySet<string> = new Set([
  '#all',
  '#headers',
  '#data',
  '#totals',
  '#this row',
]);

/**
 * Splits the inside of a structured reference into its specifiers and the
 * separators between them.
 *
 * @param inner Text between the outer brackets.
 * @returns The specifiers, separators (`','` or `':'`), and whether `@` led them.
 */
function splitSpecifiers(
  inner: string,
): { items: string[]; separators: Array<',' | ':'>; thisRow: boolean } | undefined {
  let rest = inner.trim();
  let thisRow = false;
  if (rest.startsWith('@')) {
    thisRow = true;
    rest = rest.slice(1).trim();
  }
  if (rest === '') return { items: [], separators: [], thisRow };
  if (!rest.startsWith('[')) {
    return { items: [rest], separators: [], thisRow };
  }
  const items: string[] = [];
  const separators: Array<',' | ':'> = [];
  let index = 0;
  while (index < rest.length) {
    while (index < rest.length && /\s/.test(rest[index]!)) index += 1;
    if (rest[index] !== '[') return undefined;
    let end = index + 1;
    while (end < rest.length && rest[end] !== ']') end += rest[end] === "'" ? 2 : 1;
    if (end >= rest.length) return undefined;
    items.push(rest.slice(index + 1, end));
    index = end + 1;
    while (index < rest.length && /\s/.test(rest[index]!)) index += 1;
    if (index >= rest.length) break;
    const separator = rest[index];
    if (separator !== ',' && separator !== ':') return undefined;
    separators.push(separator);
    index += 1;
    while (index < rest.length && /\s/.test(rest[index]!)) index += 1;
    if (index >= rest.length) return undefined;
  }
  return { items, separators, thisRow };
}

/**
 * Resolves one structured reference to an A1 range.
 *
 * Understands `Table1[]`, `Table1[Col]`, `Table1[#All]`, `Table1[[#Headers],[Col]]`,
 * `Table1[[#Totals],[Col]]`, `Table1[[Col1]:[Col3]]`, and the row forms
 * `Table1[@Col]` / `[@Col]` / `[[#This Row],[Col]]` (which need `context`).
 *
 * @param workbook Workbook that holds the tables.
 * @param text The reference, for example `Sales[Amount]`.
 * @param context Where the formula sits, for row-relative forms.
 * @returns A sheet-qualified absolute range such as `Data!$C$2:$C$9`, or `undefined` when it does not resolve.
 */
export function resolveStructuredReference(
  workbook: WorkbookModel,
  text: string,
  context: StructuredReferenceContext = {},
): string | undefined {
  const open = text.indexOf('[');
  if (open < 0 || !text.endsWith(']')) return undefined;
  const tableName = text.slice(0, open).trim();
  const inner = text.slice(open + 1, -1);

  let located: { sheet: SheetModel; table: TableModel } | undefined;
  if (tableName === '') {
    if (context.sheet === undefined || context.row === undefined) return undefined;
    const table = (context.sheet.tables ?? []).find((entry) => {
      const range = tableRange(entry);
      return rangeContains(range, { row: context.row!, col: context.col ?? range.start.col });
    });
    if (table !== undefined) located = { sheet: context.sheet, table };
  } else {
    located = findTableByName(workbook, tableName);
  }
  if (located === undefined) return undefined;
  const { sheet, table } = located;

  const parts = splitSpecifiers(inner);
  if (parts === undefined) return undefined;

  const sections = new Set<string>();
  const columns: string[] = [];
  const kinds: Array<'section' | 'column'> = [];
  let sawColumn = false;
  for (const item of parts.items) {
    const trimmed = item.trim();
    if (trimmed.startsWith('#')) {
      const lower = trimmed.toLowerCase();
      if (!KNOWN_STRUCTURED_SECTIONS.has(lower)) return undefined;
      if (sawColumn) return undefined;
      sections.add(lower);
      kinds.push('section');
    } else {
      sawColumn = true;
      columns.push(unescapeSpecifier(item));
      kinds.push('column');
    }
  }
  if (parts.thisRow) {
    if (sections.size > 0 && !(sections.size === 1 && sections.has('#this row'))) return undefined;
    sections.add('#this row');
  }

  // Strictly validate column span syntax: `:` is only valid once, joining the two column names.
  let span = false;
  for (let i = 0; i < parts.separators.length; i += 1) {
    if (parts.separators[i] === ':') {
      if (span) return undefined;
      if (i !== parts.separators.length - 1) return undefined;
      if (kinds[i] !== 'column' || kinds[i + 1] !== 'column') return undefined;
      span = true;
    }
  }
  if (span && columns.length !== 2) return undefined;
  if (!span && columns.length > 1) return undefined;

  const rows = tableRows(table);
  const range = tableRange(table);
  let top = rows.dataStart;
  let bottom = rows.dataEnd;
  if (sections.has('#all')) {
    if (sections.size > 1) return undefined;
    top = range.start.row;
    bottom = range.end.row;
  } else if (sections.has('#this row')) {
    if (sections.size > 1) return undefined;
    if (context.row === undefined || context.row < rows.dataStart || context.row > rows.dataEnd) return undefined;
    top = context.row;
    bottom = context.row;
  } else if (sections.size > 0) {
    // `#Headers` + `#Totals` without `#Data` is non-contiguous and invalid in Excel.
    if (sections.has('#headers') && sections.has('#totals') && !sections.has('#data')) return undefined;
    const spans: [number, number][] = [];
    if (sections.has('#headers')) {
      if (rows.header === undefined) return undefined;
      spans.push([rows.header, rows.header]);
    }
    if (sections.has('#data')) spans.push([rows.dataStart, rows.dataEnd]);
    if (sections.has('#totals')) {
      if (rows.totals === undefined) return undefined;
      spans.push([rows.totals, rows.totals]);
    }
    if (spans.length === 0) return undefined;
    top = Math.min(...spans.map((entry) => entry[0]));
    bottom = Math.max(...spans.map((entry) => entry[1]));
  }

  let firstCol = range.start.col;
  let lastCol = range.end.col;
  if (columns.length > 0) {
    const indexes = columns.map((name) =>
      table.columns.findIndex((column) => column.name.toLowerCase() === name.toLowerCase()),
    );
    if (indexes.some((index) => index < 0)) return undefined;
    firstCol = range.start.col + Math.min(...indexes);
    lastCol = range.start.col + Math.max(...indexes);
  }

  const corner = (row: number, col: number): string => `$${columnIndexToName(col)}$${row + 1}`;
  const a1 =
    top === bottom && firstCol === lastCol
      ? corner(top, firstCol)
      : `${corner(top, firstCol)}:${corner(bottom, lastCol)}`;
  return `${quoteSheetName(sheet.name)}!${a1}`;
}

/**
 * Inspects any sheet qualifier immediately preceding a table name at the end of `prefix`.
 */
function trailingSheetQualifier(
  prefix: string,
): { length: number; sheetName: string; external: boolean } | undefined {
  const quoted = /'((?:[^']|'')+)'!$/.exec(prefix);
  if (quoted !== null) {
    const raw = quoted[1]!.replace(/''/g, "'");
    return { length: quoted[0].length, sheetName: raw, external: raw.startsWith('[') };
  }
  const plain = /(?:(\[\d+\]))?([\p{L}_][\p{L}\p{N}_.]*)!$/u.exec(prefix);
  if (plain !== null) {
    return { length: plain[0].length, sheetName: plain[2]!, external: plain[1] !== undefined };
  }
  return undefined;
}

/**
 * Rewrites every structured reference of a formula as an A1 range.
 *
 * Text inside string literals and quoted sheet names is left alone, and so is
 * any reference that does not resolve, so the result is never worse than the
 * input. This is what lets an engine that only reads A1 evaluate a table formula.
 *
 * @param workbook Workbook that holds the tables.
 * @param formula Formula text, with or without its leading `=`.
 * @param context Where the formula sits, for row-relative references.
 * @returns The formula with resolvable references replaced.
 */
export function expandStructuredReferences(
  workbook: WorkbookModel,
  formula: string,
  context: StructuredReferenceContext = {},
): string {
  let output = '';
  let index = 0;
  while (index < formula.length) {
    const char = formula[index]!;
    if (char === '"') {
      let end = index + 1;
      while (end < formula.length) {
        if (formula[end] === '"') {
          if (formula[end + 1] === '"') end += 2;
          else break;
        } else end += 1;
      }
      output += formula.slice(index, Math.min(end + 1, formula.length));
      index = end + 1;
      continue;
    }
    if (char === "'") {
      let end = index + 1;
      while (end < formula.length) {
        if (formula[end] === "'") {
          if (formula[end + 1] === "'") end += 2;
          else break;
        } else end += 1;
      }
      output += formula.slice(index, Math.min(end + 1, formula.length));
      index = end + 1;
      continue;
    }
    if (char === '[') {
      const name = /[\p{L}\p{N}_.\\]*$/u.exec(output)?.[0] ?? '';
      let depth = 0;
      let end = index;
      while (end < formula.length) {
        const current = formula[end]!;
        if (current === "'") {
          end += 2;
          continue;
        }
        if (current === '[') depth += 1;
        if (current === ']') {
          depth -= 1;
          if (depth === 0) break;
        }
        end += 1;
      }
      if (depth === 0 && end < formula.length) {
        const raw = formula.slice(index, end + 1);
        const after = formula.slice(end + 1);
        // External workbook prefix (`[1]Sheet1!A1`, `[1]!Name`) is never an unqualified column reference.
        const isExternalPrefix = name === '' && /^(?:[\p{L}\p{N}_.]*)!/u.test(after);
        if (!isExternalPrefix) {
          const prefix = output.slice(0, output.length - name.length);
          const qualifier = name !== '' ? trailingSheetQualifier(prefix) : undefined;
          if (qualifier?.external !== true) {
            const resolved = resolveStructuredReference(workbook, `${name}${raw}`, context);
            if (resolved !== undefined) {
              if (qualifier !== undefined) {
                const resolvedBang = resolved.lastIndexOf('!');
                const resolvedSheetRaw = resolved.slice(0, resolvedBang);
                const resolvedSheet =
                  resolvedSheetRaw.startsWith("'") && resolvedSheetRaw.endsWith("'")
                    ? resolvedSheetRaw.slice(1, -1).replace(/''/g, "'")
                    : resolvedSheetRaw;
                if (resolvedSheet.toLocaleLowerCase() === qualifier.sheetName.toLocaleLowerCase()) {
                  output = prefix.slice(0, prefix.length - qualifier.length) + resolved;
                  index = end + 1;
                  continue;
                }
              } else {
                output = prefix + resolved;
                index = end + 1;
                continue;
              }
            }
          }
        }
      }
    }
    output += char;
    index += 1;
  }
  return output;
}
