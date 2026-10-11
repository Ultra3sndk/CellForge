/**
 * Searching a document.
 *
 * Excel's own defaults are taken here, because a search that surprises someone
 * arriving from Excel is worse than one that misses: the *displayed* text of a
 * cell is what matches, not the formula behind it, and letter case is ignored
 * unless asked otherwise. A cell showing the result of a formula is therefore
 * found by its result — which is what the eye searches for — and not by the
 * formula, which the eye cannot see.
 *
 * The search is pure and lives apart from the grid so that it can be tested
 * without a browser: only moving the selection onto a match needs a grid.
 */

import {
  parseCellKey,
  toCellKey,
  type CellModel,
  type CellRef,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

/** How a search is carried out, apart from the text being sought. */
export interface FindOptions {
  /** Whether letter case has to match. Off by default, as in Excel. */
  matchCase?: boolean;
  /** Whether the cell has to equal the query rather than contain it. */
  entireCell?: boolean;
}

/** The cell a search starts after. */
export interface FindPosition {
  sheetId: string;
  row: number;
  col: number;
}

/** A cell a search landed on. */
export interface FindMatch {
  /** Sheet the cell belongs to, so the grid can be sent to it. */
  sheetId: string;
  /** Name of that sheet, for a message the user reads. */
  sheetName: string;
  /** A1 address of the cell, without any sheet name. */
  a1: string;
  row: number;
  col: number;
  /** The text that matched, as the cell displays it. */
  text: string;
}

/** A match, and where it stands among all of them. */
export interface FindResult {
  match: FindMatch;
  /** 1-based rank of this match, and how many there are in the document. */
  index: number;
  total: number;
  /** Whether the search ran past the last match and started again at the top. */
  wrapped: boolean;
}

/**
 * Reads the text a cell shows.
 *
 * A cell that remembers how it was last displayed wins: a date, a percentage and
 * a number all keep a value that says nothing about their appearance, and it is
 * the appearance the user searches for.
 *
 * @param cell Cell to read.
 * @returns Its displayed text, empty for a cell with no value.
 */
export function displayTextOf(cell: CellModel): string {
  if (cell.w !== undefined && cell.w !== '') return cell.w;
  const { v } = cell;
  if (v === undefined || v === null) return '';
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
  return String(v);
}

/**
 * Reports whether a cell holds the text being sought.
 *
 * Case folding is the runtime's own, which covers the Latin alphabets this
 * application ships. Matching Turkish's dotless i the way a Turkish Excel would
 * needs a locale-aware fold, and is not attempted.
 *
 * @param text Displayed text of a cell.
 * @param query Text being sought.
 * @param options Case and whole-cell settings.
 * @returns Whether the cell matches.
 */
function holds(text: string, query: string, options: FindOptions): boolean {
  if (options.entireCell === true) {
    return options.matchCase === true ? text === query : text.toLowerCase() === query.toLowerCase();
  }
  return options.matchCase === true ? text.includes(query) : text.toLowerCase().includes(query.toLowerCase());
}

/**
 * Lists the cells of a sheet that exist, in the order Excel searches them.
 *
 * The model stores cells sparsely and in no particular order, so the order is
 * rebuilt here: row by row, left to right. Keys that are not addresses cannot
 * come from the reader and are skipped rather than trusted.
 *
 * @param sheet Sheet to read.
 * @returns Its cells, each with the coordinate its key names.
 */
function orderedCells(sheet: SheetModel): { ref: CellRef; cell: CellModel }[] {
  const cells: { ref: CellRef; cell: CellModel }[] = [];
  for (const [key, cell] of sheet.cells) {
    const ref = parseCellKey(key);
    if (ref === undefined) continue;
    cells.push({ ref, cell });
  }
  cells.sort((left, right) => left.ref.row - right.ref.row || left.ref.col - right.ref.col);
  return cells;
}

/**
 * Finds every cell of a workbook the query lands on.
 *
 * Hidden sheets are left out on purpose: a match nobody can be shown is not a
 * result, and sending the selection into a sheet the application has no way to
 * reveal would look like the search had done nothing.
 *
 * @param model Workbook to search.
 * @param query Text being sought.
 * @param options Case and whole-cell settings.
 * @returns The matches, in sheet order and then reading order.
 */
export function findAll(model: WorkbookModel, query: string, options: FindOptions = {}): FindMatch[] {
  if (query === '') return [];
  const matches: FindMatch[] = [];
  for (const sheet of model.sheets) {
    if (sheet.visibility !== 'visible') continue;
    for (const { ref, cell } of orderedCells(sheet)) {
      const text = displayTextOf(cell);
      if (!holds(text, query, options)) continue;
      matches.push({
        sheetId: sheet.id,
        sheetName: sheet.name,
        a1: toCellKey(ref),
        row: ref.row,
        col: ref.col,
        text,
      });
    }
  }
  return matches;
}

/**
 * Finds the first match after a position, wrapping to the top when there is none.
 *
 * @param model Workbook to search.
 * @param query Text being sought.
 * @param options Case and whole-cell settings.
 * @param from Cell the search starts *after*, typically the current match.
 * @returns The match and its rank, or `undefined` when nothing matches.
 */
export function findNext(
  model: WorkbookModel,
  query: string,
  options: FindOptions = {},
  from?: FindPosition,
): FindResult | undefined {
  const matches = findAll(model, query, options);
  if (matches.length === 0) return undefined;

  const sheetOrder = new Map<string, number>();
  model.sheets.forEach((sheet, index) => sheetOrder.set(sheet.id, index));

  /**
   * Orders a match against the position the search starts from.
   *
   * @param match Match to place.
   * @returns Negative when the match comes before the position, positive after.
   */
  const compared = (match: FindMatch): number => {
    if (from === undefined) return 1;
    const fromSheet = sheetOrder.get(from.sheetId) ?? -1;
    const matchSheet = sheetOrder.get(match.sheetId) ?? -1;
    if (matchSheet !== fromSheet) return matchSheet - fromSheet;
    if (match.row !== from.row) return match.row - from.row;
    return match.col - from.col;
  };

  const nextIndex = matches.findIndex((match) => compared(match) > 0);
  const index = nextIndex === -1 ? 0 : nextIndex;
  const match = matches[index]!;
  return { match, index: index + 1, total: matches.length, wrapped: nextIndex === -1 && from !== undefined };
}
