/**
 * A PDF of a sheet, written from the model: no browser, no printer driver.
 *
 * The pages come from `computePrintLayout`, so the PDF breaks where the preview
 * says it does. Each page draws what Excel prints and a reader would miss: the
 * cell text with its alignment, bold and italic, size and colour, solid fills,
 * gridlines and headings when the sheet asks for them, merged cells, the rows and
 * columns repeated on every page, and the header and footer.
 *
 * What it does not do, so nobody finds out in a PDF viewer: it uses the standard
 * Helvetica faces whatever font the workbook names (the widths below are
 * Helvetica's, so text is positioned correctly but looks like Helvetica); it
 * draws no borders, pictures or charts; it prints a cell's *stored* text (`w`, or
 * the value), without applying number formats the file did not already cache; and
 * it covers the Latin-1 and Windows-1252 characters — others print as `?`.
 */

import { strToU8, zlibSync } from 'fflate';
import {
  columnIndexToName,
  columnWidthPoints,
  computePrintLayout,
  cellDisplayText,
  resolveStyle,
  rowHeightPoints,
  toCellKey,
  type CellModel,
  type CellRange,
  type PrintLayout,
  type PrintPage,
  type PrintWarning,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

/** A sheet that cannot be exported, for a reason the caller can show. */
export class PdfExportError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PdfExportError';
  }
}

/** Options of {@link workbookToPdf}. */
export interface PdfExportOptions {
  /** Sheets to print: the active one (default), every visible one, or those at these indexes. */
  sheets?: 'active' | 'all' | readonly number[];
  /** File name, for `&F` in headers and footers and for the document title. */
  fileName?: string;
  /** Document title; the file name by default. */
  title?: string;
  /** When it prints, for `&D`, `&T` and the creation date; the current time by default. */
  now?: Date;
}

/** Result of {@link workbookToPdf}. */
export interface PdfExport {
  bytes: Uint8Array;
  /** Pages in the document. */
  pageCount: number;
  /** Pages per printed sheet. */
  sheets: { name: string; pages: number; scale: number }[];
  /** What the layouts warned about, sheet by sheet. */
  warnings: { sheet: string; warning: PrintWarning }[];
}

// ---------------------------------------------------------------------------
// Fonts: Helvetica metrics for Windows-1252
// ---------------------------------------------------------------------------

/** Advance widths of Helvetica for U+0020..U+007E, in 1/1000 em. */
const HELVETICA = [
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584,
  584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611,
  278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722,
  500, 500, 500, 334, 260, 334, 584,
];

/** The same for Helvetica-Bold. */
const HELVETICA_BOLD = [
  278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584,
  584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611,
  333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, 611, 611, 389, 556, 333, 611, 556, 778,
  556, 556, 500, 389, 280, 389, 584,
];

/** Accented letters measure like the letter they are built on. */
const LATIN1_BASE = 'AAAAAA\u00c6CEEEEIIII\u00d0NOOOOO\u00d7\u00d8UUUUY\u00de\u00dfaaaaaa\u00e6ceeeeiiii\u00f0nooooo\u00f7\u00f8uuuuy\u00feY';

/** Widths of the Latin-1 characters that are not accented letters (regular and bold are alike). */
const LATIN1_OTHER: Record<number, number> = {
  0xa0: 278, 0xa1: 333, 0xa2: 556, 0xa3: 556, 0xa4: 556, 0xa5: 556, 0xa6: 260, 0xa7: 556, 0xa8: 333, 0xa9: 737, 0xaa: 370, 0xab: 556, 0xac: 584,
  0xad: 333, 0xae: 737, 0xaf: 333, 0xb0: 400, 0xb1: 584, 0xb2: 333, 0xb3: 333, 0xb4: 333, 0xb5: 556, 0xb6: 537, 0xb7: 278, 0xb8: 333, 0xb9: 333,
  0xba: 365, 0xbb: 556, 0xbc: 834, 0xbd: 834, 0xbe: 834, 0xbf: 611, 0xc6: 1000, 0xd0: 722, 0xd7: 584, 0xd8: 778, 0xde: 667, 0xdf: 611,
  0xe6: 889, 0xf0: 556, 0xf7: 584, 0xf8: 611, 0xfe: 556,
};

/** Unicode characters of Windows-1252 outside Latin-1, to their byte. */
const CP1252: Record<number, number> = {
  0x20ac: 0x80, 0x201a: 0x82, 0x0192: 0x83, 0x201e: 0x84, 0x2026: 0x85, 0x2020: 0x86, 0x2021: 0x87, 0x02c6: 0x88, 0x2030: 0x89, 0x0160: 0x8a,
  0x2039: 0x8b, 0x0152: 0x8c, 0x017d: 0x8e, 0x2018: 0x91, 0x2019: 0x92, 0x201c: 0x93, 0x201d: 0x94, 0x2022: 0x95, 0x2013: 0x96, 0x2014: 0x97,
  0x02dc: 0x98, 0x2122: 0x99, 0x0161: 0x9a, 0x203a: 0x9b, 0x0153: 0x9c, 0x017e: 0x9e, 0x0178: 0x9f,
};

/** Widths of the 0x80..0x9F bytes. */
const CP1252_WIDTH: Record<number, number> = {
  0x80: 556, 0x82: 222, 0x83: 556, 0x84: 333, 0x85: 1000, 0x86: 556, 0x87: 556, 0x88: 333, 0x89: 1000, 0x8a: 667, 0x8b: 333, 0x8c: 1000,
  0x8e: 611, 0x91: 222, 0x92: 222, 0x93: 333, 0x94: 333, 0x95: 350, 0x96: 556, 0x97: 1000, 0x98: 333, 0x99: 1000, 0x9a: 500, 0x9b: 333,
  0x9c: 944, 0x9e: 500, 0x9f: 667,
};

/**
 * Converts text to Windows-1252 bytes.
 *
 * @param text Text to convert.
 * @returns One byte per character; what the encoding lacks becomes `?`, and tabs and line breaks become spaces.
 */
function toWinAnsi(text: string): number[] {
  const bytes: number[] = [];
  for (const character of text) {
    const code = character.codePointAt(0)!;
    if (code === 9 || code === 10 || code === 13) bytes.push(0x20);
    else if (code >= 0x20 && code <= 0x7e) bytes.push(code);
    else if (code >= 0xa0 && code <= 0xff) bytes.push(code);
    else bytes.push(CP1252[code] ?? 0x3f);
  }
  return bytes;
}

/**
 * Measures one Windows-1252 byte.
 *
 * @param byte Character byte.
 * @param bold Whether the face is bold.
 * @returns Advance in 1/1000 em.
 */
function byteWidth(byte: number, bold: boolean): number {
  const table = bold ? HELVETICA_BOLD : HELVETICA;
  if (byte >= 0x20 && byte <= 0x7e) return table[byte - 0x20]!;
  if (byte >= 0x80 && byte <= 0x9f) return CP1252_WIDTH[byte] ?? 556;
  const other = LATIN1_OTHER[byte];
  if (other !== undefined) return other;
  if (byte >= 0xc0 && byte <= 0xff) {
    const base = LATIN1_BASE.charCodeAt(byte - 0xc0);
    if (base >= 0x20 && base <= 0x7e) return table[base - 0x20]!;
  }
  return 556;
}

/**
 * Measures text.
 *
 * @param bytes Windows-1252 bytes.
 * @param size Font size in points.
 * @param bold Whether the face is bold.
 * @returns Width in points.
 */
function measure(bytes: readonly number[], size: number, bold: boolean): number {
  let total = 0;
  for (const byte of bytes) total += byteWidth(byte, bold);
  return (total * size) / 1000;
}

/**
 * Writes bytes as a PDF literal string.
 *
 * @param bytes Windows-1252 bytes.
 * @returns The string with its parentheses, escaped.
 */
function literal(bytes: readonly number[]): string {
  let output = '(';
  for (const byte of bytes) {
    if (byte === 0x28 || byte === 0x29 || byte === 0x5c) output += `\\${String.fromCharCode(byte)}`;
    else if (byte < 0x20 || byte > 0x7e) output += `\\${byte.toString(8).padStart(3, '0')}`;
    else output += String.fromCharCode(byte);
  }
  return `${output})`;
}

// ---------------------------------------------------------------------------
// Drawing helpers
// ---------------------------------------------------------------------------

/** Fonts the document declares. */
const FONT_NAMES = ['Helvetica', 'Helvetica-Bold', 'Helvetica-Oblique', 'Helvetica-BoldOblique'] as const;

/**
 * Formats a number for a content stream.
 *
 * @param value Number to write.
 * @returns At most three decimals, no exponent.
 */
function n(value: number): string {
  const text = value.toFixed(3);
  return text.replace(/\.?0+$/, '') || '0';
}

/**
 * Reads an ARGB or RGB hex colour as PDF `rg` components.
 *
 * @param hex Colour such as `FFFF0000`.
 * @returns Three components in 0…1, or `undefined` when the text is not a colour.
 */
function rgb(hex: string | undefined): string | undefined {
  if (hex === undefined) return undefined;
  const digits = /^(?:[0-9A-Fa-f]{2})?([0-9A-Fa-f]{6})$/.exec(hex)?.[1];
  if (digits === undefined) return undefined;
  const part = (offset: number): string => n(Number.parseInt(digits.slice(offset, offset + 2), 16) / 255);
  return `${part(0)} ${part(2)} ${part(4)}`;
}

/** A column or row as a page lays it out: its index and where it sits. */
interface Track {
  index: number;
  start: number;
  size: number;
  /** Repeated title rather than the page's own share. */
  title: boolean;
}

/**
 * Lays out the columns or rows of a page one after the other.
 *
 * @param titles Repeated indexes drawn first.
 * @param range First and last index of the page's own share.
 * @param size Length of one index in unscaled points.
 * @param scale Scale factor.
 * @param offset Where the first track starts.
 * @returns The tracks and the total length.
 */
function lay(
  titles: { start: number; end: number } | undefined,
  range: { first: number; last: number },
  size: (index: number) => number,
  scale: number,
  offset: number,
): { tracks: Track[]; length: number } {
  const tracks: Track[] = [];
  let position = offset;
  const push = (index: number, title: boolean): void => {
    const length = size(index) * scale;
    tracks.push({ index, start: position, size: length, title });
    position += length;
  };
  if (titles !== undefined) for (let index = titles.start; index <= titles.end; index += 1) push(index, true);
  for (let index = range.first; index <= range.last; index += 1) push(index, false);
  return { tracks, length: position - offset };
}

/**
 * Reads what a cell prints.
 *
 * @param cell The cell.
 * @returns Its text and whether it is a number.
 */
function textOf(cell: CellModel): { text: string; numeric: boolean } {
  return { text: cellDisplayText(cell), numeric: typeof cell.v === 'number' };
}

/**
 * Cuts text into lines that fit a width, on spaces.
 *
 * @param bytes Windows-1252 bytes.
 * @param width Room in points.
 * @param size Font size.
 * @param bold Whether the face is bold.
 * @returns The lines; a word longer than the width gets a line of its own.
 */
function wrap(bytes: readonly number[], width: number, size: number, bold: boolean): number[][] {
  const lines: number[][] = [];
  let line: number[] = [];
  const words: number[][] = [];
  let word: number[] = [];
  for (const byte of bytes) {
    if (byte === 0x20) {
      words.push(word);
      word = [];
    } else {
      word.push(byte);
    }
  }
  words.push(word);
  for (const next of words) {
    const candidate = line.length === 0 ? next : [...line, 0x20, ...next];
    if (line.length > 0 && measure(candidate, size, bold) > width) {
      lines.push(line);
      line = next;
    } else {
      line = candidate;
    }
  }
  lines.push(line);
  return lines;
}

/**
 * Draws one page of a sheet.
 *
 * @param workbook Workbook owning the styles.
 * @param sheet Worksheet being printed.
 * @param layout Layout of the sheet.
 * @param page Page to draw.
 * @returns The content stream.
 */
function drawPage(workbook: WorkbookModel, sheet: SheetModel, layout: PrintLayout, page: PrintPage): string {
  const out: string[] = [];
  const scale = layout.scale / 100;
  const paperWidth = layout.paper.widthPoints;
  const paperHeight = layout.paper.heightPoints;
  const left = layout.margins.left * 72;
  const top = layout.margins.top * 72;
  const printableWidth = paperWidth - (layout.margins.left + layout.margins.right) * 72;
  const printableHeight = paperHeight - (layout.margins.top + layout.margins.bottom) * 72;

  const headingWidth = layout.printHeadings ? 26 * scale : 0;
  const headingHeight = layout.printHeadings ? 14 * scale : 0;

  const columns = lay(
    page.titleColumns,
    { first: page.range.start.col, last: page.range.end.col },
    (index) => columnWidthPoints(sheet, index),
    scale,
    0,
  );
  const rows = lay(
    page.titleRows,
    { first: page.range.start.row, last: page.range.end.row },
    (index) => rowHeightPoints(sheet, index),
    scale,
    0,
  );
  const totalWidth = headingWidth + columns.length;
  const totalHeight = headingHeight + rows.length;
  const originX = left + (layout.centerHorizontally ? Math.max(0, (printableWidth - totalWidth) / 2) : 0);
  const originY = paperHeight - top - (layout.centerVertically ? Math.max(0, (printableHeight - totalHeight) / 2) : 0);

  const x = (track: Track): number => originX + headingWidth + track.start;
  const y = (track: Track): number => originY - headingHeight - track.start; // top edge of the row

  // Merged cells: the anchor draws the whole block; the others draw nothing.
  const anchors = new Map<string, CellRange>();
  const covered = new Set<string>();
  for (const merge of sheet.merges) {
    anchors.set(toCellKey(merge.start), merge);
    for (let row = merge.start.row; row <= merge.end.row; row += 1) {
      for (let column = merge.start.col; column <= merge.end.col; column += 1) {
        if (row !== merge.start.row || column !== merge.start.col) covered.add(toCellKey({ row, col: column }));
      }
    }
  }

  const columnByIndex = new Map(columns.tracks.map((track) => [track.index, track]));
  const rowByIndex = new Map(rows.tracks.map((track) => [track.index, track]));

  // Fills first, so no fill covers the text of its neighbour.
  const cells: { key: string; cell: CellModel; column: Track; row: Track; width: number; height: number }[] = [];
  for (const row of rows.tracks) {
    for (const column of columns.tracks) {
      const key = toCellKey({ row: row.index, col: column.index });
      if (covered.has(key)) continue;
      const cell = sheet.cells.get(key);
      if (cell === undefined) continue;
      let width = column.size;
      let height = row.size;
      const merge = anchors.get(key);
      if (merge !== undefined) {
        width = 0;
        height = 0;
        for (let index = merge.start.col; index <= merge.end.col; index += 1) width += columnByIndex.get(index)?.size ?? 0;
        for (let index = merge.start.row; index <= merge.end.row; index += 1) height += rowByIndex.get(index)?.size ?? 0;
      }
      cells.push({ key, cell, column, row, width, height });
    }
  }

  for (const { cell, column, row, width, height } of cells) {
    const fill = resolveStyle(workbook, cell.s).fill;
    const color = fill?.pattern === 'solid' && fill.gradient === undefined ? rgb(fill.fgColor) : undefined;
    if (color !== undefined) {
      out.push(`${color} rg ${n(x(column))} ${n(y(row) - height)} ${n(width)} ${n(height)} re f`);
    }
  }

  // Gridlines and headings.
  if (layout.printGridlines || layout.printHeadings) {
    out.push('0.62 G 0.5 w');
    if (layout.printGridlines) {
      for (const row of [...rows.tracks, undefined]) {
        const at = row === undefined ? originY - headingHeight - rows.length : y(row);
        out.push(`${n(originX + headingWidth)} ${n(at)} m ${n(originX + headingWidth + columns.length)} ${n(at)} l S`);
      }
      for (const column of [...columns.tracks, undefined]) {
        const at = column === undefined ? originX + headingWidth + columns.length : x(column);
        out.push(`${n(at)} ${n(originY - headingHeight)} m ${n(at)} ${n(originY - headingHeight - rows.length)} l S`);
      }
    }
  }
  if (layout.printHeadings) {
    const size = 9 * scale;
    out.push('0.93 g');
    out.push(`${n(originX)} ${n(originY - headingHeight)} ${n(headingWidth + columns.length)} ${n(headingHeight)} re f`);
    out.push(`${n(originX)} ${n(originY - headingHeight - rows.length)} ${n(headingWidth)} ${n(rows.length)} re f`);
    out.push('0.62 G 0.5 w');
    out.push(`${n(originX)} ${n(originY - headingHeight)} ${n(headingWidth + columns.length)} ${n(headingHeight + rows.length)} re S`);
    out.push('0 g');
    for (const column of columns.tracks) {
      const bytes = toWinAnsi(columnIndexToName(column.index));
      const width = measure(bytes, size, false);
      out.push(`BT /F1 ${n(size)} Tf ${n(x(column) + (column.size - width) / 2)} ${n(originY - headingHeight + (headingHeight - size) / 2 + size * 0.22)} Td ${literal(bytes)} Tj ET`);
    }
    for (const row of rows.tracks) {
      const bytes = toWinAnsi(String(row.index + 1));
      const width = measure(bytes, size, false);
      out.push(`BT /F1 ${n(size)} Tf ${n(originX + (headingWidth - width) / 2)} ${n(y(row) - row.size + (row.size - size) / 2 + size * 0.22)} Td ${literal(bytes)} Tj ET`);
    }
  }

  // Text. A left-aligned text may run over the empty cells on its right, as it does in Excel.
  const occupied = (rowIndex: number, columnIndex: number): boolean => {
    const other = sheet.cells.get(toCellKey({ row: rowIndex, col: columnIndex }));
    return other !== undefined && cellDisplayText(other) !== '';
  };
  for (const { cell, column, row, width, height } of cells) {
    const { text, numeric } = textOf(cell);
    if (text === '') continue;
    const style = resolveStyle(workbook, cell.s);
    const font = style.font;
    const bold = font?.bold === true;
    const italic = font?.italic === true;
    const faceIndex = (bold ? 1 : 0) + (italic ? 2 : 0);
    const size = (font?.size ?? 11) * scale;
    const pad = 2 * scale;
    const alignment = style.alignment;
    const horizontal =
      alignment?.horizontal === 'left' || alignment?.horizontal === 'right' || alignment?.horizontal === 'center'
        ? alignment.horizontal
        : numeric
          ? 'right'
          : cell.t === 'b' || cell.t === 'e'
            ? 'center'
            : 'left';
    const wrapped = alignment?.wrapText === true && !numeric;
    let bytes = toWinAnsi(text);
    const available = Math.max(0, width - 2 * pad);

    // A number that does not fit is shown as hashes, as Excel does, never cut to a wrong value.
    if (numeric && measure(bytes, size, bold) > available) {
      const hash = measure([0x23], size, bold);
      bytes = Array.from({ length: Math.max(1, Math.floor(available / hash)) }, () => 0x23);
    }

    const lines = wrapped ? wrap(bytes, available, size, bold) : [bytes];
    const lineHeight = size * 1.15;
    const blockHeight = lines.length * lineHeight;
    const vertical = wrapped ? 'top' : (alignment?.vertical ?? 'bottom');
    const topEdge = y(row);
    const firstBaseline =
      vertical === 'top' || vertical === 'justify'
        ? topEdge - pad - size * 0.8
        : vertical === 'center'
          ? topEdge - (height - blockHeight) / 2 - size * 0.8
          : topEdge - height + pad + (lines.length - 1) * lineHeight + size * 0.22;

    // Room the text may use: its cell, plus the empty cells it can spill over.
    const clipLeft = x(column);
    let clipRight = x(column) + width;
    if (!wrapped && !numeric && horizontal === 'left') {
      for (const next of columns.tracks.filter((track) => track.index > column.index)) {
        if (occupied(row.index, next.index) || next.title !== column.title) break;
        clipRight = x(next) + next.size;
      }
    }

    out.push('q');
    out.push(`${n(clipLeft)} ${n(topEdge - height)} ${n(clipRight - clipLeft)} ${n(height)} re W n`);
    out.push(`${rgb(font?.color) ?? '0 0 0'} rg`);
    lines.forEach((line, lineIndex) => {
      const lineWidth = measure(line, size, bold);
      const startX =
        horizontal === 'right'
          ? x(column) + width - pad - lineWidth
          : horizontal === 'center'
            ? x(column) + (width - lineWidth) / 2
            : x(column) + pad + (alignment?.indent ?? 0) * 3 * scale;
      out.push(`BT /F${faceIndex + 1} ${n(size)} Tf ${n(startX)} ${n(firstBaseline - lineIndex * lineHeight)} Td ${literal(line)} Tj ET`);
      if (font?.underline === true) {
        out.push(`${n(size * 0.06)} w ${n(startX)} ${n(firstBaseline - lineIndex * lineHeight - size * 0.12)} m ${n(startX + lineWidth)} ${n(firstBaseline - lineIndex * lineHeight - size * 0.12)} l S`);
      }
    });
    out.push('Q');
  }

  // Header and footer, at the margins the sheet states, never scaled.
  const sections = (value: { left: string; center: string; right: string }, baseline: number): void => {
    const size = 10;
    const place = (text: string, mode: 'left' | 'center' | 'right'): void => {
      if (text === '') return;
      const bytes = toWinAnsi(text);
      const width = measure(bytes, size, false);
      const startX = mode === 'left' ? left : mode === 'right' ? paperWidth - layout.margins.right * 72 - width : left + (printableWidth - width) / 2;
      out.push(`0 g BT /F1 ${size} Tf ${n(startX)} ${n(baseline)} Td ${literal(bytes)} Tj ET`);
    };
    place(value.left, 'left');
    place(value.center, 'center');
    place(value.right, 'right');
  };
  sections(page.header, paperHeight - layout.margins.header * 72 - 10 * 0.8);
  sections(page.footer, layout.margins.footer * 72);
  return out.join('\n');
}

// ---------------------------------------------------------------------------
// The document
// ---------------------------------------------------------------------------

/**
 * Formats a date as a PDF date string, in UTC.
 *
 * @param date Date to write.
 * @returns Text such as `D:20260203040506Z`.
 */
function pdfDate(date: Date): string {
  const p = (value: number, width = 2): string => String(value).padStart(width, '0');
  return `D:${p(date.getUTCFullYear(), 4)}${p(date.getUTCMonth() + 1)}${p(date.getUTCDate())}${p(date.getUTCHours())}${p(date.getUTCMinutes())}${p(date.getUTCSeconds())}Z`;
}

/**
 * Chooses the sheets to print.
 *
 * @param model Workbook to print.
 * @param which What the caller asked for.
 * @returns The worksheets, in workbook order; hidden ones are never chosen by `all`.
 */
function chooseSheets(model: WorkbookModel, which: PdfExportOptions['sheets']): SheetModel[] {
  if (which === 'all') return model.sheets.filter((sheet) => sheet.visibility === 'visible');
  if (which === undefined || which === 'active') {
    const active = model.sheets[model.activeSheet] ?? model.sheets[0];
    return active === undefined ? [] : [active];
  }
  return which.flatMap((index) => {
    const sheet = model.sheets[index];
    return sheet === undefined ? [] : [sheet];
  });
}

/**
 * Prints sheets of a workbook to a PDF.
 *
 * @param model Workbook to print.
 * @param options Which sheets, the file name, and the time the print is stamped with.
 * @returns The document and what was printed.
 * @throws PdfExportError when there is nothing to print.
 */
export function workbookToPdf(model: WorkbookModel, options: PdfExportOptions = {}): PdfExport {
  const now = options.now ?? new Date();
  const fileName = options.fileName ?? '';
  const chosen = chooseSheets(model, options.sheets);
  if (chosen.length === 0) throw new PdfExportError('There is no sheet to print.');

  const encoder = new TextEncoder();
  const objects: Uint8Array[] = [];
  const add = (body: Uint8Array | string): number => {
    objects.push(typeof body === 'string' ? encoder.encode(body) : body);
    return objects.length;
  };
  // Object numbers that later objects name are fixed up front.
  const catalog = add('');
  const pagesRoot = add('');
  const info = add('');
  const fontIds = FONT_NAMES.map((name) => add(`<< /Type /Font /Subtype /Type1 /BaseFont /${name} /Encoding /WinAnsiEncoding >>`));
  const resources = add(`<< /Font << ${fontIds.map((id, index) => `/F${index + 1} ${id} 0 R`).join(' ')} >> >>`);

  const pageIds: number[] = [];
  const summary: PdfExport['sheets'] = [];
  const warnings: PdfExport['warnings'] = [];
  for (const sheet of chosen) {
    const layout = computePrintLayout(model, sheet, { fileName, now });
    for (const warning of layout.warnings) warnings.push({ sheet: sheet.name, warning });
    summary.push({ name: sheet.name, pages: layout.pageCount, scale: layout.scale });
    for (const page of layout.pages) {
      const content = zlibSync(strToU8(drawPage(model, sheet, layout, page)));
      const header = encoder.encode(`<< /Length ${content.length} /Filter /FlateDecode >>\nstream\n`);
      const footer = encoder.encode('\nendstream');
      const stream = new Uint8Array(header.length + content.length + footer.length);
      stream.set(header, 0);
      stream.set(content, header.length);
      stream.set(footer, header.length + content.length);
      const contentId = add(stream);
      pageIds.push(
        add(
          `<< /Type /Page /Parent ${pagesRoot} 0 R /MediaBox [0 0 ${n(layout.paper.widthPoints)} ${n(layout.paper.heightPoints)}] /Resources ${resources} 0 R /Contents ${contentId} 0 R >>`,
        ),
      );
    }
  }
  if (pageIds.length === 0) throw new PdfExportError('There is nothing to print.');

  const title = options.title ?? (fileName === '' ? undefined : fileName);
  objects[catalog - 1] = encoder.encode(`<< /Type /Catalog /Pages ${pagesRoot} 0 R >>`);
  objects[pagesRoot - 1] = encoder.encode(`<< /Type /Pages /Kids [${pageIds.map((id) => `${id} 0 R`).join(' ')}] /Count ${pageIds.length} >>`);
  objects[info - 1] = encoder.encode(
    `<< /Producer ${literal(toWinAnsi('CellForge'))} /CreationDate (${pdfDate(now)})${title === undefined ? '' : ` /Title ${literal(toWinAnsi(title))}`} >>`,
  );

  // Assemble: header, objects, cross-reference table, trailer.
  const chunks: Uint8Array[] = [];
  let length = 0;
  const push = (chunk: Uint8Array): void => {
    chunks.push(chunk);
    length += chunk.length;
  };
  push(Uint8Array.from([...encoder.encode('%PDF-1.4\n%'), 0xe2, 0xe3, 0xcf, 0xd3, 0x0a]));
  const offsets: number[] = [];
  objects.forEach((body, index) => {
    offsets.push(length);
    push(encoder.encode(`${index + 1} 0 obj\n`));
    push(body);
    push(encoder.encode('\nendobj\n'));
  });
  const xref = length;
  let table = `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`;
  for (const offset of offsets) table += `${String(offset).padStart(10, '0')} 00000 n \n`;
  table += `trailer\n<< /Size ${objects.length + 1} /Root ${catalog} 0 R /Info ${info} 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  push(encoder.encode(table));

  const bytes = new Uint8Array(length);
  let at = 0;
  for (const chunk of chunks) {
    bytes.set(chunk, at);
    at += chunk.length;
  }
  return { bytes, pageCount: pageIds.length, sheets: summary, warnings };
}
