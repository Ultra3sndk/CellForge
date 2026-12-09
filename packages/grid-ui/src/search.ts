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
  /** Search inside formula text (`=SUM(...)`) in addition to displayed text. */
  searchInFormulas?: boolean;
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
      const text = searchableTextOf(cell, options);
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

function searchableTextOf(cell: CellModel, options: FindOptions): string {
  if (options.searchInFormulas === true && cell.f !== undefined && cell.f !== '') {
    return `=${cell.f}`;
  }
  return displayTextOf(cell);
}

function replaceText(
  source: string,
  query: string,
  replacement: string,
  options: FindOptions,
): string | undefined {
  if (query === '') return undefined;
  if (options.entireCell === true) {
    return holds(source, query, options) ? replacement : undefined;
  }
  if (options.matchCase === true) {
    if (!source.includes(query)) return undefined;
    return source.split(query).join(replacement);
  }
  const escaped = query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const pattern = new RegExp(escaped, 'gi');
  if (!pattern.test(source)) return undefined;
  pattern.lastIndex = 0;
  return source.replace(pattern, () => replacement);
}

function applyReplacedString(cell: CellModel, nextText: string, wasFormula: boolean): CellModel {
  const next: CellModel = { ...cell };
  delete next.w;
  if (wasFormula || nextText.startsWith('=')) {
    const raw = nextText.startsWith('=') ? nextText.slice(1) : nextText;
    if (raw === '') {
      delete next.f;
      delete next.v;
      next.t = 'z';
    } else {
      next.f = raw;
      delete next.v;
      next.t = 'z';
    }
    return next;
  }
  delete next.f;
  delete next.F;
  delete next.D;
  if (nextText === '') {
    delete next.v;
    next.t = 'z';
    return next;
  }
  const trimmed = nextText.trim();
  if (/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) {
      next.t = 'n';
      next.v = num;
      return next;
    }
  }
  if (trimmed.toUpperCase() === 'TRUE' || trimmed.toUpperCase() === 'FALSE') {
    next.t = 'b';
    next.v = trimmed.toUpperCase() === 'TRUE';
    return next;
  }
  next.t = 's';
  next.v = nextText;
  return next;
}

/**
 * Replaces the matching text in a single located cell, mutating the model in place.
 *
 * @returns `true` if the cell was modified.
 */
export function replaceMatchInWorkbook(
  model: WorkbookModel,
  match: FindMatch,
  query: string,
  replacement: string,
  options: FindOptions = {},
): boolean {
  const sheet = model.sheets.find((entry) => entry.id === match.sheetId);
  if (sheet === undefined) return false;
  const cell = sheet.cells.get(match.a1);
  if (cell === undefined) return false;
  const inFormula = options.searchInFormulas === true && cell.f !== undefined && cell.f !== '';
  const source = inFormula ? `=${cell.f}` : displayTextOf(cell);
  const replaced = replaceText(source, query, replacement, options);
  if (replaced === undefined || replaced === source) return false;
  sheet.cells.set(match.a1, applyReplacedString(cell, replaced, inFormula));
  return true;
}

/**
 * Replaces every matching visible cell in the workbook, mutating the model in place.
 *
 * @returns Count of replaced cells and their locations.
 */
export function replaceAllInWorkbook(
  model: WorkbookModel,
  query: string,
  replacement: string,
  options: FindOptions = {},
): { count: number; replaced: FindMatch[] } {
  const matches = findAll(model, query, options);
  const replaced: FindMatch[] = [];
  for (const match of matches) {
    if (replaceMatchInWorkbook(model, match, query, replacement, options)) {
      replaced.push(match);
    }
  }
  return { count: replaced.length, replaced };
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
