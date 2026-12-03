/**
 * Page setup and print areas, independent of any file format.
 *
 * The setup of a page — orientation, paper, scale, margins, headers and footers,
 * manual breaks — is a field of the worksheet (`SheetModel.pageSetup`). The print
 * area and the rows and columns repeated on every page are not: a file states
 * them as defined names (`_xlnm.Print_Area`, `_xlnm.Print_Titles`) scoped to the
 * sheet, and keeping a second copy on the sheet would be two truths to keep in
 * step. They stay defined names, and the functions here read and write them.
 *
 * Headers and footers are text in Excel's code language, `&L` `&C` `&R` for the
 * three sections and `&P` for the page number among them. They are kept as
 * written; {@link parseHeaderFooter} splits one and {@link renderHeaderFooter}
 * says what it prints on a given page.
 */

import {
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  columnIndexToName,
  columnNameToIndex,
  normalizeRange,
  quoteSheetName,
  type CellRange,
} from './address.js';
import { clonePlain } from './clone.js';
import type {
  DefinedNameModel,
  HeaderFooterModel,
  PageMarginsModel,
  PageOrientation,
  PageSetupModel,
  SheetModel,
  WorkbookModel,
} from './types.js';

/** Defined name of the print area. */
export const PRINT_AREA_NAME = '_xlnm.Print_Area';

/** Defined name of the repeated rows and columns. */
export const PRINT_TITLES_NAME = '_xlnm.Print_Titles';

/** Margins of Excel's "Normal" preset, in inches. */
export const NORMAL_MARGINS: Readonly<PageMarginsModel> = {
  left: 0.7,
  right: 0.7,
  top: 0.75,
  bottom: 0.75,
  header: 0.3,
  footer: 0.3,
};

/** Excel's margin presets, in inches. */
export const MARGIN_PRESETS: Readonly<Record<'normal' | 'wide' | 'narrow', Readonly<PageMarginsModel>>> = {
  normal: NORMAL_MARGINS,
  wide: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 },
  narrow: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
};

/** A paper size: its Excel code and its portrait dimensions. */
export interface PaperSize {
  code: number;
  name: string;
  /** Portrait width in points (1/72 inch). */
  widthPoints: number;
  /** Portrait height in points. */
  heightPoints: number;
}

const inches = (width: number, height: number): [number, number] => [width * 72, height * 72];
const millimetres = (width: number, height: number): [number, number] => [(width / 25.4) * 72, (height / 25.4) * 72];

/** Paper sizes Excel names by code; the rest of the 118 are not listed. */
export const PAPER_SIZES: readonly PaperSize[] = [
  { code: 1, name: 'Letter', ...dims(inches(8.5, 11)) },
  { code: 3, name: 'Tabloid', ...dims(inches(11, 17)) },
  { code: 5, name: 'Legal', ...dims(inches(8.5, 14)) },
  { code: 7, name: 'Executive', ...dims(inches(7.25, 10.5)) },
  { code: 8, name: 'A3', ...dims(millimetres(297, 420)) },
  { code: 9, name: 'A4', ...dims(millimetres(210, 297)) },
  { code: 11, name: 'A5', ...dims(millimetres(148, 210)) },
  { code: 12, name: 'B4 (JIS)', ...dims(millimetres(257, 364)) },
  { code: 13, name: 'B5 (JIS)', ...dims(millimetres(182, 257)) },
];

/**
 * Names the two sides of a paper size.
 *
 * @param pair Width and height in points.
 * @returns The fields of {@link PaperSize} that hold them.
 */
function dims(pair: [number, number]): { widthPoints: number; heightPoints: number } {
  return { widthPoints: pair[0], heightPoints: pair[1] };
}

/** The paper a sheet prints on when its file does not say: A4, which this project's users read. */
export const DEFAULT_PAPER_CODE = 9;

/**
 * Looks a paper size up.
 *
 * @param code Excel paper size code.
 * @returns The size, or `undefined` when the code is not one this module knows.
 */
export function paperSizeByCode(code: number): PaperSize | undefined {
  return PAPER_SIZES.find((size) => size.code === code);
}

/**
 * Resolves the paper of a page setup.
 *
 * An unknown code (a printer-specific size) falls back to A4 rather than failing:
 * the preview and the PDF then say so through `known: false`.
 *
 * @param setup Page setup, or `undefined` for the defaults.
 * @returns Width and height in points after orientation, and whether the code was known.
 */
export function resolvePaper(setup: PageSetupModel | undefined): {
  name: string;
  widthPoints: number;
  heightPoints: number;
  orientation: PageOrientation;
  known: boolean;
} {
  const wanted = setup?.paperSize ?? DEFAULT_PAPER_CODE;
  const found = paperSizeByCode(wanted);
  const size = found ?? paperSizeByCode(DEFAULT_PAPER_CODE)!;
  const orientation = setup?.orientation ?? 'portrait';
  const landscape = orientation === 'landscape';
  return {
    name: size.name,
    widthPoints: landscape ? size.heightPoints : size.widthPoints,
    heightPoints: landscape ? size.widthPoints : size.heightPoints,
    orientation,
    known: found !== undefined,
  };
}

/**
 * Copies a page setup so later edits cannot reach the original.
 *
 * @param setup Setup to copy.
 * @returns An independent copy.
 */
export function clonePageSetup(setup: PageSetupModel): PageSetupModel {
  return clonePlain(setup);
}

/** Fields a patch can name; used to reject a misspelled one rather than store it. */
const PATCH_FIELDS: ReadonlySet<string> = new Set([
  'orientation',
  'paperSize',
  'scale',
  'fitToPage',
  'fitToWidth',
  'fitToHeight',
  'firstPageNumber',
  'pageOrder',
  'blackAndWhite',
  'draft',
  'margins',
  'printGridlines',
  'printHeadings',
  'centerHorizontally',
  'centerVertically',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'autoPageBreaks',
  'preservedAttributes',
]);

/**
 * Checks a page setup and says what is wrong with it.
 *
 * @param setup Setup to check.
 * @returns One message per problem; empty when the setup is usable.
 */
export function validatePageSetup(setup: PageSetupModel): string[] {
  const problems: string[] = [];
  const integer = (value: unknown, min: number, max: number): boolean =>
    typeof value === 'number' && Number.isInteger(value) && value >= min && value <= max;

  for (const key of Object.keys(setup)) if (!PATCH_FIELDS.has(key)) problems.push(`Unknown page setup field "${key}".`);
  if (setup.orientation !== undefined && setup.orientation !== 'portrait' && setup.orientation !== 'landscape') {
    problems.push('The orientation is portrait or landscape.');
  }
  if (setup.paperSize !== undefined && !integer(setup.paperSize, 1, 32_767)) problems.push('The paper size is an Excel paper code, a positive whole number.');
  if (setup.scale !== undefined && !integer(setup.scale, 10, 400)) problems.push('The scale is a whole percentage from 10 to 400.');
  if (setup.fitToWidth !== undefined && !integer(setup.fitToWidth, 0, 32_767)) problems.push('fitToWidth is a whole number of pages, 0 or more.');
  if (setup.fitToHeight !== undefined && !integer(setup.fitToHeight, 0, 32_767)) problems.push('fitToHeight is a whole number of pages, 0 or more.');
  if (setup.firstPageNumber !== undefined && !integer(setup.firstPageNumber, -32_767, 32_767)) {
    problems.push('The first page number is a whole number.');
  }
  if (setup.pageOrder !== undefined && setup.pageOrder !== 'downThenOver' && setup.pageOrder !== 'overThenDown') {
    problems.push('The page order is downThenOver or overThenDown.');
  }
  if (setup.margins !== undefined) {
    for (const side of ['left', 'right', 'top', 'bottom', 'header', 'footer'] as const) {
      const value = setup.margins[side];
      if (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 50) {
        problems.push(`The ${side} margin is a number of inches from 0 to 50.`);
      }
    }
  }
  const breaks = (name: 'rowBreaks' | 'colBreaks', max: number): void => {
    const list = setup[name];
    if (list === undefined) return;
    if (!Array.isArray(list) || list.some((value, index) => !integer(value, 1, max) || (index > 0 && value <= list[index - 1]!))) {
      problems.push(`${name} is a strictly ascending list of whole indexes from 1 to ${max}.`);
    }
  };
  breaks('rowBreaks', MAX_ROW_INDEX);
  breaks('colBreaks', MAX_COLUMN_INDEX);
  if (setup.headerFooter !== undefined) {
    for (const key of ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'] as const) {
      const text = setup.headerFooter[key];
      if (text !== undefined && typeof text !== 'string') problems.push(`${key} is text.`);
      // Excel refuses a header or footer longer than 255 characters.
      else if (text !== undefined && text.length > 255) problems.push(`${key} is longer than the 255 characters Excel accepts.`);
    }
  }
  return problems;
}

/**
 * Reads a sheet's page setup.
 *
 * Returns a defensive copy so callers cannot bypass {@link validatePageSetup} by
 * mutating nested fields directly.
 *
 * @param sheet Worksheet to read.
 * @returns The setup; empty when the file stated none.
 */
export function getPageSetup(sheet: SheetModel): PageSetupModel {
  return sheet.pageSetup === undefined ? {} : clonePageSetup(sheet.pageSetup);
}

/**
 * Changes a sheet's page setup.
 *
 * A field given as `undefined` is removed; a field not named is left as it is.
 * The result is checked as a whole, so a patch that would leave the setup
 * unusable changes nothing.
 *
 * @param sheet Worksheet to edit.
 * @param patch Fields to set or remove.
 * @returns A defensive copy of the setup now in force.
 * @throws RangeError naming what is wrong, and leaving the sheet untouched.
 */
export function setPageSetup(sheet: SheetModel, patch: { [K in keyof PageSetupModel]?: PageSetupModel[K] | undefined }): PageSetupModel {
  const next: Record<string, unknown> = { ...clonePageSetup(sheet.pageSetup ?? {}) };
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined) delete next[key];
    else next[key] = clonePlain(value);
  }
  const setup = next as PageSetupModel;
  const problems = validatePageSetup(setup);
  if (problems.length > 0) throw new RangeError(problems.join(' '));
  if (setup.rowBreaks?.length === 0) delete setup.rowBreaks;
  if (setup.colBreaks?.length === 0) delete setup.colBreaks;
  if (Object.keys(setup).length === 0) delete sheet.pageSetup;
  else sheet.pageSetup = setup;
  return sheet.pageSetup === undefined ? {} : clonePageSetup(sheet.pageSetup);
}

/**
 * Applies one of Excel's margin presets.
 *
 * @param sheet Worksheet to edit.
 * @param preset `normal`, `wide` or `narrow`.
 */
export function applyMarginPreset(sheet: SheetModel, preset: keyof typeof MARGIN_PRESETS): void {
  setPageSetup(sheet, { margins: { ...MARGIN_PRESETS[preset] } });
}

/**
 * Starts a new page before a row or a column.
 *
 * @param sheet Worksheet to edit.
 * @param axis `row` or `col`.
 * @param index 0-based index of the first row or column of the new page; 1 or more.
 */
export function insertPageBreak(sheet: SheetModel, axis: 'row' | 'col', index: number): void {
  const name = axis === 'row' ? 'rowBreaks' : 'colBreaks';
  const current = sheet.pageSetup?.[name] ?? [];
  if (current.includes(index)) return;
  setPageSetup(sheet, { [name]: [...current, index].sort((a, b) => a - b) });
}

/**
 * Removes a manual page break.
 *
 * @param sheet Worksheet to edit.
 * @param axis `row` or `col`.
 * @param index 0-based index it was inserted at.
 * @returns `true` when there was one.
 */
export function removePageBreak(sheet: SheetModel, axis: 'row' | 'col', index: number): boolean {
  const name = axis === 'row' ? 'rowBreaks' : 'colBreaks';
  const current = sheet.pageSetup?.[name] ?? [];
  if (!current.includes(index)) return false;
  setPageSetup(sheet, { [name]: current.filter((value) => value !== index) });
  return true;
}

// ---------------------------------------------------------------------------
// Print area and titles
// ---------------------------------------------------------------------------

/**
 * Splits a defined name's formula at the commas that separate its references.
 *
 * @param text Formula text.
 * @returns The references, trimmed.
 */
function splitReferences(text: string): string[] {
  const parts: string[] = [];
  let current = '';
  let quoted = false;
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index]!;
    if (character === "'") {
      quoted = !quoted;
      current += character;
    } else if (character === ',' && !quoted) {
      parts.push(current.trim());
      current = '';
    } else {
      current += character;
    }
  }
  if (current.trim() !== '') parts.push(current.trim());
  return parts;
}

/**
 * Parses the sheet prefix before `!` in a print reference.
 */
function parseSheetPrefix(raw: string): string | undefined {
  const trimmed = raw.trim();
  if (trimmed === '') return undefined;
  if (trimmed.startsWith("'")) {
    if (!trimmed.endsWith("'") || trimmed.length < 2) return undefined;
    const inner = trimmed.slice(1, -1);
    if (inner.replace(/''/g, '').includes("'")) return undefined;
    const unescaped = inner.replace(/''/g, "'");
    if (unescaped.startsWith('[')) return undefined;
    return unescaped;
  }
  if (trimmed.includes('[') || trimmed.includes(']') || trimmed.includes("'")) return undefined;
  return trimmed;
}

/**
 * Reads one reference of a print name.
 *
 * Accepts `Sheet!$A$1:$C$5`, a single cell, whole rows (`$1:$5`) and whole columns
 * (`$A:$C`), with or without the sheet name and properly placed dollar signs.
 * When `expectedSheetName` is provided, a prefix naming another worksheet is rejected.
 *
 * @param text Reference text.
 * @param expectedSheetName Optional sheet name that any sheet prefix must match.
 * @returns The range, or `undefined` when the text is not valid for the sheet.
 */
export function parseAreaReference(text: string, expectedSheetName?: string): CellRange | undefined {
  const bang = text.lastIndexOf('!');
  let local: string;
  if (bang >= 0) {
    const sheetName = parseSheetPrefix(text.slice(0, bang));
    if (sheetName === undefined) return undefined;
    if (expectedSheetName !== undefined && sheetName.toLocaleLowerCase() !== expectedSheetName.toLocaleLowerCase()) {
      return undefined;
    }
    local = text.slice(bang + 1).trim();
  } else {
    local = text.trim();
  }

  let match = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6}))?$/.exec(local);
  if (match !== null) {
    const startCol = columnNameToIndex(match[1]!);
    const endCol = columnNameToIndex(match[3] ?? match[1]!);
    const startRow = Number(match[2]) - 1;
    const endRow = Number(match[4] ?? match[2]) - 1;
    if (
      startCol === undefined ||
      endCol === undefined ||
      startRow < 0 ||
      endRow < 0 ||
      startRow > MAX_ROW_INDEX ||
      endRow > MAX_ROW_INDEX
    ) {
      return undefined;
    }
    return normalizeRange({ start: { row: startRow, col: startCol }, end: { row: endRow, col: endCol } });
  }
  match = /^\$?([1-9]\d{0,6}):\$?([1-9]\d{0,6})$/.exec(local);
  if (match !== null) {
    const first = Number(match[1]) - 1;
    const last = Number(match[2]) - 1;
    if (first < 0 || last < 0 || first > MAX_ROW_INDEX || last > MAX_ROW_INDEX) return undefined;
    return normalizeRange({ start: { row: first, col: 0 }, end: { row: last, col: MAX_COLUMN_INDEX } });
  }
  match = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/.exec(local);
  if (match !== null) {
    const first = columnNameToIndex(match[1]!);
    const last = columnNameToIndex(match[2]!);
    if (first === undefined || last === undefined) return undefined;
    return normalizeRange({ start: { row: 0, col: first }, end: { row: MAX_ROW_INDEX, col: last } });
  }
  return undefined;
}

/**
 * Writes a range as a reference of a print name, absolute, with its sheet.
 *
 * @param sheetName Worksheet name.
 * @param range Range to write.
 * @returns Text such as `'Q1 2026'!$A$1:$C$5`, `Feuil1!$1:$3` or `Feuil1!$A:$B`.
 * @throws RangeError when any row or column index is not an integer within worksheet bounds.
 */
export function formatAreaReference(sheetName: string, range: CellRange): string {
  const { start, end } = normalizeRange(range);
  if (
    !Number.isInteger(start.row) ||
    !Number.isInteger(end.row) ||
    start.row < 0 ||
    end.row > MAX_ROW_INDEX ||
    !Number.isInteger(start.col) ||
    !Number.isInteger(end.col) ||
    start.col < 0 ||
    end.col > MAX_COLUMN_INDEX
  ) {
    throw new RangeError(
      `Print area out of worksheet bounds: rows ${start.row}..${end.row}, cols ${start.col}..${end.col}`,
    );
  }
  const prefix = `${quoteSheetName(sheetName)}!`;
  const wholeRows = start.col === 0 && end.col === MAX_COLUMN_INDEX;
  const wholeColumns = start.row === 0 && end.row === MAX_ROW_INDEX;
  if (wholeRows && !wholeColumns) return `${prefix}$${start.row + 1}:$${end.row + 1}`;
  if (wholeColumns && !wholeRows) return `${prefix}$${columnIndexToName(start.col)}:$${columnIndexToName(end.col)}`;
  const first = `$${columnIndexToName(start.col)}$${start.row + 1}`;
  const last = `$${columnIndexToName(end.col)}$${end.row + 1}`;
  return first === last ? `${prefix}${first}` : `${prefix}${first}:${last}`;
}

/**
 * Finds a sheet's print name.
 *
 * @param workbook Workbook to search.
 * @param sheet Worksheet the name is scoped to.
 * @param name `_xlnm.Print_Area` or `_xlnm.Print_Titles`.
 * @returns The defined name, or `undefined`.
 */
function printName(workbook: WorkbookModel, sheet: SheetModel, name: string): DefinedNameModel | undefined {
  return workbook.definedNames.find((entry) => entry.sheetId === sheet.id && entry.name.toLowerCase() === name.toLowerCase());
}

/**
 * Sets or removes a sheet's print name.
 *
 * @param workbook Workbook to edit.
 * @param sheet Worksheet the name is scoped to.
 * @param name Print name.
 * @param refersTo New formula, or `undefined` to remove the name.
 */
function writePrintName(workbook: WorkbookModel, sheet: SheetModel, name: string, refersTo: string | undefined): void {
  const existing = printName(workbook, sheet, name);
  if (refersTo === undefined) {
    if (existing !== undefined) workbook.definedNames.splice(workbook.definedNames.indexOf(existing), 1);
    return;
  }
  if (existing !== undefined) existing.refersTo = refersTo;
  else workbook.definedNames.push({ name, refersTo, sheetId: sheet.id });
}

/**
 * Reads a sheet's print area.
 *
 * @param workbook Workbook owning the defined names.
 * @param sheet Worksheet to read.
 * @returns The areas, in the order the file lists them; `undefined` when the whole used range prints.
 */
export function getPrintArea(workbook: WorkbookModel, sheet: SheetModel): CellRange[] | undefined {
  const entry = printName(workbook, sheet, PRINT_AREA_NAME);
  if (entry === undefined) return undefined;
  const areas = splitReferences(entry.refersTo).map((part) => parseAreaReference(part, sheet.name));
  const found = areas.filter((area): area is CellRange => area !== undefined);
  return found.length === 0 ? undefined : found;
}

/**
 * Sets or clears a sheet's print area.
 *
 * @param workbook Workbook to edit.
 * @param sheet Worksheet to edit.
 * @param areas The ranges to print, each on its own page; `undefined` or empty to print everything.
 */
export function setPrintArea(workbook: WorkbookModel, sheet: SheetModel, areas: readonly CellRange[] | undefined): void {
  writePrintName(
    workbook,
    sheet,
    PRINT_AREA_NAME,
    areas === undefined || areas.length === 0 ? undefined : areas.map((area) => formatAreaReference(sheet.name, area)).join(','),
  );
}

/** Rows and columns repeated on every page, as inclusive 0-based bounds. */
export interface PrintTitles {
  rows?: { start: number; end: number };
  columns?: { start: number; end: number };
}

/**
 * Reads the rows and columns a sheet repeats on every page.
 *
 * @param workbook Workbook owning the defined names.
 * @param sheet Worksheet to read.
 * @returns The titles, or `undefined` when none are set.
 */
export function getPrintTitles(workbook: WorkbookModel, sheet: SheetModel): PrintTitles | undefined {
  const entry = printName(workbook, sheet, PRINT_TITLES_NAME);
  if (entry === undefined) return undefined;
  const titles: PrintTitles = {};
  for (const part of splitReferences(entry.refersTo)) {
    const range = parseAreaReference(part, sheet.name);
    if (range === undefined) continue;
    if (range.start.col === 0 && range.end.col === MAX_COLUMN_INDEX) {
      titles.rows = { start: range.start.row, end: range.end.row };
    } else if (range.start.row === 0 && range.end.row === MAX_ROW_INDEX) {
      titles.columns = { start: range.start.col, end: range.end.col };
    }
  }
  return titles.rows === undefined && titles.columns === undefined ? undefined : titles;
}

/**
 * Sets or clears the rows and columns a sheet repeats on every page.
 *
 * @param workbook Workbook to edit.
 * @param sheet Worksheet to edit.
 * @param titles What to repeat; `undefined` or empty to repeat nothing.
 * @throws RangeError when any row or column bound is out of worksheet range.
 */
export function setPrintTitles(workbook: WorkbookModel, sheet: SheetModel, titles: PrintTitles | undefined): void {
  const parts: string[] = [];
  if (titles?.columns !== undefined) {
    parts.push(
      formatAreaReference(sheet.name, {
        start: { row: 0, col: titles.columns.start },
        end: { row: MAX_ROW_INDEX, col: titles.columns.end },
      }),
    );
  }
  if (titles?.rows !== undefined) {
    parts.push(
      formatAreaReference(sheet.name, {
        start: { row: titles.rows.start, col: 0 },
        end: { row: titles.rows.end, col: MAX_COLUMN_INDEX },
      }),
    );
  }
  writePrintName(workbook, sheet, PRINT_TITLES_NAME, parts.length === 0 ? undefined : parts.join(','));
}

/**
 * Points a sheet's print names at its new name after a rename.
 *
 * The name is scoped to the sheet, so its stale prefix is read without matching
 * `sheet.name` and rewritten to the new name.
 *
 * @param workbook Workbook owning the defined names.
 * @param sheet Worksheet that was renamed, carrying its new name.
 */
export function retargetPrintNames(workbook: WorkbookModel, sheet: SheetModel): void {
  const areaEntry = printName(workbook, sheet, PRINT_AREA_NAME);
  if (areaEntry !== undefined) {
    const areas = splitReferences(areaEntry.refersTo)
      .map((part) => parseAreaReference(part))
      .filter((area): area is CellRange => area !== undefined);
    if (areas.length > 0) setPrintArea(workbook, sheet, areas);
  }
  const titlesEntry = printName(workbook, sheet, PRINT_TITLES_NAME);
  if (titlesEntry !== undefined) {
    const titles: PrintTitles = {};
    for (const part of splitReferences(titlesEntry.refersTo)) {
      const range = parseAreaReference(part);
      if (range === undefined) continue;
      if (range.start.col === 0 && range.end.col === MAX_COLUMN_INDEX) {
        titles.rows = { start: range.start.row, end: range.end.row };
      } else if (range.start.row === 0 && range.end.row === MAX_ROW_INDEX) {
        titles.columns = { start: range.start.col, end: range.end.col };
      }
    }
    if (titles.rows !== undefined || titles.columns !== undefined) {
      setPrintTitles(workbook, sheet, titles);
    }
  }
}

// ---------------------------------------------------------------------------
// Headers and footers
// ---------------------------------------------------------------------------

/** The three sections of a header or footer. */
export interface HeaderFooterSections {
  left: string;
  center: string;
  right: string;
}

/** What a header or footer can say about the page it is printed on. */
export interface HeaderFooterContext {
  /** Number of this page (after `firstPageNumber`). */
  page: number;
  /** Number of pages. */
  pages: number;
  sheetName: string;
  fileName: string;
  /** Optional directory path for `&Z`; omitted when no path separate from `fileName` is known. */
  filePath?: string;
  /** When it prints; the caller states it so a preview is reproducible. */
  now: Date;
}

/**
 * Splits a header or footer into its sections.
 *
 * Text before any `&L`, `&C` or `&R` (case-insensitive) is the center section, as
 * Excel reads it. Codes are left in the text: {@link renderHeaderFooter} resolves them.
 *
 * @param text Header or footer in Excel's code language.
 * @returns The three sections.
 */
export function parseHeaderFooter(text: string): HeaderFooterSections {
  const sections: HeaderFooterSections = { left: '', center: '', right: '' };
  let current: keyof HeaderFooterSections = 'center';
  for (let index = 0; index < text.length; index += 1) {
    const character = text[index]!;
    if (character !== '&') {
      sections[current] += character;
      continue;
    }
    const next = text[index + 1];
    const upper = next?.toUpperCase();
    if (upper === 'L' || upper === 'C' || upper === 'R') {
      current = upper === 'L' ? 'left' : upper === 'C' ? 'center' : 'right';
      index += 1;
    } else if (next === undefined) {
      sections[current] += '&';
    } else {
      // Any other code (`&P`, `&"Arial,Bold"`, `&12`) belongs to the section.
      sections[current] += `&${next}`;
      index += 1;
    }
  }
  return sections;
}

const pad = (value: number, width = 2): string => String(value).padStart(width, '0');

/**
 * Resolves the codes of one section to the text it prints.
 *
 * Supported (case-insensitive): `&P` page (with optional Excel offset `&P+n` /
 * `&P-n`), `&N` pages, `&D` date, `&T` time, `&F` file name, `&Z` file path,
 * `&A` sheet, `&&` an ampersand, and `&+n` / `&-n` legacy offsets. Font, size,
 * colour and style codes (`&"Arial,Bold"`, `&12`, `&K00FF00`, `&B`, `&I`, `&U`,
 * `&S`, `&X`, `&Y`, `&E`, `&G`) are dropped: they style text, and the preview
 * has no use for them.
 *
 * @param section Section text.
 * @param context The page it prints on.
 * @returns Plain text.
 */
export function renderSection(section: string, context: HeaderFooterContext): string {
  let output = '';
  for (let index = 0; index < section.length; index += 1) {
    const character = section[index]!;
    if (character !== '&') {
      output += character;
      continue;
    }
    const code = section[index + 1];
    if (code === undefined) {
      output += '&';
      break;
    }
    index += 1;
    const upper = code.toUpperCase();
    switch (upper) {
      case '&':
        output += '&';
        break;
      case 'P': {
        const offsetMatch = /^([+-])(\d+)/.exec(section.slice(index + 1));
        if (offsetMatch !== null) {
          const sign = offsetMatch[1] === '+' ? 1 : -1;
          output += String(context.page + sign * Number(offsetMatch[2]));
          index += offsetMatch[0].length;
        } else {
          output += String(context.page);
        }
        break;
      }
      case 'N':
        output += String(context.pages);
        break;
      case 'D':
        output += `${pad(context.now.getFullYear(), 4)}-${pad(context.now.getMonth() + 1)}-${pad(context.now.getDate())}`;
        break;
      case 'T':
        output += `${pad(context.now.getHours())}:${pad(context.now.getMinutes())}:${pad(context.now.getSeconds())}`;
        break;
      case 'F':
        output += context.fileName;
        break;
      case 'Z':
        output += context.filePath ?? '';
        break;
      case 'A':
        output += context.sheetName;
        break;
      case '"': {
        // `&"Font,Style"`: skip to the closing quote.
        const close = section.indexOf('"', index + 1);
        index = close < 0 ? section.length : close;
        break;
      }
      case 'K': {
        // `&KRRGGBB` (or `&KTTSNN` for a theme colour): six characters.
        index += 6;
        break;
      }
      case '+':
      case '-': {
        const digits = /^\d+/.exec(section.slice(index + 1))?.[0];
        if (digits !== undefined) {
          output += String(context.page + (upper === '+' ? 1 : -1) * Number(digits));
          index += digits.length;
        }
        break;
      }
      default:
        if (/\d/.test(code)) {
          // `&12`: a font size, one or more digits.
          while (/\d/.test(section[index + 1] ?? '')) index += 1;
        }
        // `&B` `&I` `&U` `&S` `&X` `&Y` `&E` `&G`: styling.
        break;
    }
  }
  return output;
}

/**
 * Says what a header or footer prints on a page.
 *
 * @param text Header or footer in Excel's code language.
 * @param context The page it prints on.
 * @returns The three sections as plain text.
 */
export function renderHeaderFooter(text: string | undefined, context: HeaderFooterContext): HeaderFooterSections {
  const sections = parseHeaderFooter(text ?? '');
  return {
    left: renderSection(sections.left, context),
    center: renderSection(sections.center, context),
    right: renderSection(sections.right, context),
  };
}

/**
 * Chooses the header and the footer a page uses.
 *
 * @param setup The sheet's header and footer settings.
 * @param pageIndex 0-based position of the page among the sheet's pages.
 * @param pageNumber Printed number of the page (it decides odd and even).
 * @returns The header and footer texts, either may be absent.
 */
export function headerFooterFor(
  setup: HeaderFooterModel | undefined,
  pageIndex: number,
  pageNumber: number,
): { header: string | undefined; footer: string | undefined } {
  if (setup === undefined) return { header: undefined, footer: undefined };
  if (setup.differentFirst === true && pageIndex === 0) return { header: setup.firstHeader, footer: setup.firstFooter };
  if (setup.differentOddEven === true && pageNumber % 2 === 0) return { header: setup.evenHeader, footer: setup.evenFooter };
  return { header: setup.oddHeader, footer: setup.oddFooter };
}
