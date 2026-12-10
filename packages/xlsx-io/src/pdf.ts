/**
 * A PDF of a sheet, written from the model: no browser, no printer driver.
 *
 * The pages come from `computePrintLayout`, so the PDF breaks where the preview
 * says it does. Each page draws what Excel prints and a reader would miss: the
 * cell text with its alignment, bold and italic, size and colour, solid fills,
 * cell borders (solid, medium, thick, dashed, dotted, double with colour),
 * vector charts anchored on the sheet, gridlines and headings when the sheet
 * asks for them, merged cells, the rows and columns repeated on every page, and
 * the header and footer.
 *
 * Uses standard Type1 Helvetica faces (isomorphic, zero browser/font binary
 * dependency), WinAnsi encoding with clean Unicode normalization/transliteration
 * for math/typographic symbols and Latin-Extended letters, and UTF-16BE metadata.
 */

import { strToU8, unzlibSync, zlibSync } from 'fflate';
import {
  cellDisplayText,
  cellNumericValue,
  columnIndexToName,
  columnWidthPoints,
  computePrintLayout,
  evaluateConditionalFormats,
  forEachCellInRange,
  parseRange,
  resolveSparklineValues,
  resolveStyle,
  rowHeightPoints,
  sheetByName,
  sniffImage,
  toCellKey,
  type BorderEdgeModel,
  type CellModel,
  type CellRange,
  type ChartModel,
  type ConditionalFormatIconSet,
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
const LATIN1_BASE = 'AAAAAA\u00c6CEEEEIIII\u00d0NOOOOO\u00d7\u00d8UUUUY\u00de\u00dfaaaaaa\u00e6ceeeeiiii\u00f0nooooo\u00f7\u00f8uuuuy\u00fey';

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

/** Clean ASCII/WinAnsi transliterations for common Unicode characters outside Windows-1252. */
const UNICODE_FALLBACKS: Readonly<Record<number, string>> = {
  0x2009: ' ', // thin space
  0x202f: ' ', // narrow no-break space (French thousands separator!)
  0x2002: ' ',
  0x2003: ' ',
  0x2212: '-', // minus sign
  0x2010: '-',
  0x2011: '-',
  0x2032: "'",
  0x2033: '"',
  0x2264: '<=',
  0x2265: '>=',
  0x2260: '!=',
  0x2248: '~',
  0x2192: '->',
  0x2190: '<-',
  0x2194: '<->',
  0x221e: 'inf',
  0x221a: 'sqrt',
  0x2211: 'SUM',
  0x03c0: 'pi',
  0x03b1: 'alpha',
  0x03b2: 'beta',
  0x03b3: 'gamma',
  0x03b4: 'delta',
  0x03a9: 'Ohm',
  0x03bc: '\u00b5',
  0x2070: '0',
  0x2074: '4',
  0x2075: '5',
  0x2076: '6',
  0x2077: '7',
  0x2078: '8',
  0x2079: '9',
  0x0141: 'L',
  0x0142: 'l',
  0x2713: 'v',
  0x2714: 'v',
  0x2717: 'x',
  0x2718: 'x',
  0x20b9: 'INR',
  0x20bd: 'RUB',
  0x20a9: 'KRW',
  0x2191: '^',
  0x2193: 'v',
  0x25b2: '^',
  0x25bc: 'v',
  0x25b6: '>',
  0x25c0: '<',
  0x2605: '*',
  0x2606: '*',
  0x25cf: 'o',
  0x25cb: 'o',
  0x2261: '==',
  0x2208: 'in',
  0x2205: '0',
};

/**
 * Converts text to Windows-1252 bytes with Unicode normalization & clean fallbacks.
 *
 * @param text Text to convert.
 * @returns One byte per encoded glyph; unmappable symbols become `?`, and tabs/line breaks become spaces.
 */
function toWinAnsi(text: string): number[] {
  const bytes: number[] = [];
  const pushDirect = (code: number): boolean => {
    if (code === 9 || code === 10 || code === 13) {
      bytes.push(0x20);
      return true;
    }
    if ((code >= 0x20 && code <= 0x7e) || (code >= 0xa0 && code <= 0xff)) {
      bytes.push(code);
      return true;
    }
    const cp = CP1252[code];
    if (cp !== undefined) {
      bytes.push(cp);
      return true;
    }
    return false;
  };
  for (const character of text) {
    const code = character.codePointAt(0)!;
    if (pushDirect(code)) continue;
    const mapped = UNICODE_FALLBACKS[code];
    if (mapped !== undefined) {
      for (const ch of mapped) {
        if (!pushDirect(ch.codePointAt(0)!)) bytes.push(0x3f);
      }
      continue;
    }
    // Strip combining marks for Latin-Extended characters (e.g. č → c, ę → e, ő → o).
    const stripped = character.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (stripped.length > 0 && stripped !== character) {
      for (const ch of stripped) {
        if (!pushDirect(ch.codePointAt(0)!)) bytes.push(0x3f);
      }
      continue;
    }
    bytes.push(0x3f);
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

/** Maximum `#` overflow markers drawn in one cell. */
const MAX_HASH_COUNT = 256;

/** Normalized merge bounds, precomputed once per sheet. */
interface NormalizedMerge {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

/** Precomputed merge index of a sheet so pages never iterate full-sheet ranges. */
interface SheetMergeIndex {
  merges: NormalizedMerge[];
  anchors: Map<string, NormalizedMerge>;
}

/**
 * Normalizes every merge range of a worksheet once before drawing its pages.
 *
 * @param merges Raw merge ranges from the sheet.
 * @returns Normalized list and anchor lookup.
 */
function buildMergeIndex(merges: readonly CellRange[]): SheetMergeIndex {
  const normalized: NormalizedMerge[] = [];
  const anchors = new Map<string, NormalizedMerge>();
  for (const merge of merges) {
    const entry: NormalizedMerge = {
      minRow: Math.min(merge.start.row, merge.end.row),
      maxRow: Math.max(merge.start.row, merge.end.row),
      minCol: Math.min(merge.start.col, merge.end.col),
      maxCol: Math.max(merge.start.col, merge.end.col),
    };
    normalized.push(entry);
    anchors.set(toCellKey({ row: entry.minRow, col: entry.minCol }), entry);
  }
  return { merges: normalized, anchors };
}

/**
 * Draws one page of a sheet.
 *
 * @param workbook Workbook owning the styles.
 * @param sheet Worksheet being printed.
 * @param layout Layout of the sheet.
 * @param page Page to draw.
 * @param mergeIndex Precomputed normalized merges of the sheet.
 * @returns The content stream.
 */
function drawPage(
  workbook: WorkbookModel,
  sheet: SheetModel,
  layout: PrintLayout,
  page: PrintPage,
  mergeIndex: SheetMergeIndex,
  imageNames: ReadonlyMap<string, string>,
): string {
  const out: string[] = [];
  const baseScale = Number.isFinite(layout.scale) && layout.scale > 0 ? layout.scale / 100 : 1;
  const paperWidth = layout.paper.widthPoints;
  const paperHeight = layout.paper.heightPoints;
  const left = layout.margins.left * 72;
  const top = layout.margins.top * 72;
  const printableWidth = paperWidth - (layout.margins.left + layout.margins.right) * 72;
  const printableHeight = paperHeight - (layout.margins.top + layout.margins.bottom) * 72;

  const measureTracks = (scaleFactor: number) => ({
    headingWidth: layout.printHeadings ? 26 * scaleFactor : 0,
    headingHeight: layout.printHeadings ? 14 * scaleFactor : 0,
    columns: lay(
      page.titleColumns,
      { first: page.range.start.col, last: page.range.end.col },
      (index) => columnWidthPoints(sheet, index),
      scaleFactor,
      0,
    ),
    rows: lay(
      page.titleRows,
      { first: page.range.start.row, last: page.range.end.row },
      (index) => rowHeightPoints(sheet, index),
      scaleFactor,
      0,
    ),
  });

  let scale = baseScale;
  let tracks = measureTracks(scale);
  if (
    layout.printHeadings &&
    printableWidth > 0 &&
    printableHeight > 0 &&
    (tracks.headingWidth + tracks.columns.length > printableWidth ||
      tracks.headingHeight + tracks.rows.length > printableHeight)
  ) {
    const fitWidth = printableWidth / (tracks.headingWidth + tracks.columns.length);
    const fitHeight = printableHeight / (tracks.headingHeight + tracks.rows.length);
    const fit = Math.min(1, fitWidth, fitHeight);
    if (Number.isFinite(fit) && fit > 0 && fit < 1) {
      scale = baseScale * fit;
      tracks = measureTracks(scale);
    }
  }

  const { headingWidth, headingHeight, columns, rows } = tracks;
  const totalWidth = headingWidth + columns.length;
  const totalHeight = headingHeight + rows.length;
  const originX = left + (layout.centerHorizontally ? Math.max(0, (printableWidth - totalWidth) / 2) : 0);
  const originY = paperHeight - top - (layout.centerVertically ? Math.max(0, (printableHeight - totalHeight) / 2) : 0);

  const x = (track: Track): number => originX + headingWidth + track.start;
  const y = (track: Track): number => originY - headingHeight - track.start; // top edge of the row

  // Merged cells clamped to the tracks actually drawn on this page (prevents OOM on A1:A1048576).
  const { anchors, merges } = mergeIndex;
  const covered = new Set<string>();
  if (merges.length > 0 && rows.tracks.length > 0 && columns.tracks.length > 0) {
    let pageMinRow = rows.tracks[0]!.index;
    let pageMaxRow = pageMinRow;
    for (const track of rows.tracks) {
      if (track.index < pageMinRow) pageMinRow = track.index;
      if (track.index > pageMaxRow) pageMaxRow = track.index;
    }
    let pageMinCol = columns.tracks[0]!.index;
    let pageMaxCol = pageMinCol;
    for (const track of columns.tracks) {
      if (track.index < pageMinCol) pageMinCol = track.index;
      if (track.index > pageMaxCol) pageMaxCol = track.index;
    }
    for (const merge of merges) {
      if (merge.maxRow < pageMinRow || merge.minRow > pageMaxRow || merge.maxCol < pageMinCol || merge.minCol > pageMaxCol) {
        continue;
      }
      for (const r of rows.tracks) {
        if (r.index < merge.minRow || r.index > merge.maxRow) continue;
        for (const c of columns.tracks) {
          if (c.index < merge.minCol || c.index > merge.maxCol) continue;
          if (r.index !== merge.minRow || c.index !== merge.minCol) {
            covered.add(toCellKey({ row: r.index, col: c.index }));
          }
        }
      }
    }
  }

  // Fills first, so no fill covers the text of its neighbour.
  const cells: { key: string; cell: CellModel; column: Track; row: Track; width: number; height: number; merged: boolean }[] = [];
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
        for (const colTrack of columns.tracks) {
          if (colTrack.index >= merge.minCol && colTrack.index <= merge.maxCol) width += colTrack.size;
        }
        for (const rowTrack of rows.tracks) {
          if (rowTrack.index >= merge.minRow && rowTrack.index <= merge.maxRow) height += rowTrack.size;
        }
      }
      cells.push({ key, cell, column, row, width, height, merged: merge !== undefined });
    }
  }

  const cfEffects =
    sheet.conditionalFormats !== undefined && sheet.conditionalFormats.length > 0
      ? evaluateConditionalFormats(sheet)
      : undefined;

  for (const { key, cell, column, row, width, height } of cells) {
    const styleIdx = cell.s ?? sheet.rowStyles?.get(row.index) ?? sheet.colStyles?.get(column.index);
    const fill = resolveStyle(workbook, styleIdx).fill;
    const cf = cfEffects?.get(key);
    const color =
      (cf?.fillColor !== undefined ? rgb(cf.fillColor) : undefined) ??
      (fill?.pattern === 'solid' && fill.gradient === undefined ? rgb(fill.fgColor ?? fill.bgColor) : undefined);
    if (color !== undefined) {
      out.push(`${color} rg ${n(x(column))} ${n(y(row) - height)} ${n(width)} ${n(height)} re f`);
    }
    if (cf?.dataBarRatio !== undefined && cf.dataBarRatio > 0) {
      const barRgb = rgb(cf.dataBarColor ?? '638EC6') ?? '0.388 0.557 0.776';
      const barW = Math.max(1, width * cf.dataBarRatio);
      const inset = Math.min(1.5 * scale, height * 0.15);
      out.push(`${barRgb} rg ${n(x(column))} ${n(y(row) - height + inset)} ${n(barW)} ${n(Math.max(1, height - 2 * inset))} re f`);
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

  // Explicit cell borders (drawn above fills & gridlines, below text).
  drawCellBorders(out, workbook, sheet, cells, x, y, scale);
  if (layout.printHeadings) {
    const size = 9 * scale;
    out.push('0.93 g');
    out.push(`${n(originX)} ${n(originY - headingHeight)} ${n(headingWidth + columns.length)} ${n(headingHeight)} re f`);
    out.push(`${n(originX)} ${n(originY - headingHeight - rows.length)} ${n(headingWidth)} ${n(rows.length)} re f`);
    out.push('0.62 G 0.5 w');
    out.push(`${n(originX)} ${n(originY - headingHeight - rows.length)} ${n(headingWidth + columns.length)} ${n(headingHeight + rows.length)} re S`);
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

  // Text. A left-aligned text may run over the empty unmerged cells on its right, as it does in Excel.
  const occupied = (rowIndex: number, columnIndex: number): boolean => {
    const key = toCellKey({ row: rowIndex, col: columnIndex });
    if (covered.has(key) || anchors.has(key)) return true;
    const other = sheet.cells.get(key);
    return other !== undefined && cellDisplayText(other) !== '';
  };
  for (const { cell, column, row, width, height, merged } of cells) {
    const cf = cfEffects?.get(toCellKey({ row: row.index, col: column.index }));
    let iconSpace = 0;
    if (cf?.iconSet !== undefined && cf.iconIndex !== undefined) {
      const iconSize = Math.min(height * 0.65, 9 * scale);
      drawCellIconSet(
        out,
        cf.iconSet,
        cf.iconIndex,
        x(column) + 2.5 * scale,
        y(row) - height + (height - iconSize) / 2,
        iconSize,
      );
      iconSpace = iconSize + 3.5 * scale;
      if (cf.iconShowValue === false) continue;
    }
    const { text, numeric } = textOf(cell);
    if (text === '') continue;
    const styleIdx = cell.s ?? sheet.rowStyles?.get(row.index) ?? sheet.colStyles?.get(column.index);
    const style = resolveStyle(workbook, styleIdx);
    const font = style.font;
    const bold = font?.bold === true || cf?.bold === true;
    const italic = font?.italic === true || cf?.italic === true;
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
    const available = Math.max(0, width - 2 * pad - iconSpace);

    let lines: number[][];
    if (numeric) {
      let bytes = toWinAnsi(text);
      // A number that does not fit is shown as hashes, as Excel does, never cut to a wrong value.
      if (measure(bytes, size, bold) > available) {
        const hash = measure([0x23], size, bold);
        const hashCount = hash > 0 ? Math.min(MAX_HASH_COUNT, Math.max(1, Math.floor(available / hash))) : 1;
        bytes = Array.from({ length: hashCount }, () => 0x23);
      }
      lines = [bytes];
    } else {
      // Split explicit line breaks before converting to WinAnsi so manual newlines survive.
      const paragraphs = text.split(/\r\n|\r|\n/);
      lines = wrapped
        ? paragraphs.flatMap((paragraph) => wrap(toWinAnsi(paragraph), available, size, bold))
        : paragraphs.map((paragraph) => toWinAnsi(paragraph));
    }

    const lineHeight = size * 1.15;
    const blockHeight = lines.length * lineHeight;
    const vertical = alignment?.vertical ?? (wrapped ? 'top' : 'bottom');
    const topEdge = y(row);
    const firstBaseline =
      vertical === 'top' || vertical === 'justify'
        ? topEdge - pad - size * 0.8
        : vertical === 'middle' || vertical === 'center'
          ? topEdge - (height - blockHeight) / 2 - size * 0.8
          : topEdge - height + pad + (lines.length - 1) * lineHeight + size * 0.22;

    // Room the text may use: its cell, plus the empty cells it can spill over.
    const clipLeft = x(column);
    let clipRight = x(column) + width;
    if (!wrapped && !numeric && !merged && horizontal === 'left') {
      for (const next of columns.tracks.filter((track) => track.index > column.index)) {
        if (occupied(row.index, next.index) || next.title !== column.title) break;
        clipRight = x(next) + next.size;
      }
    }

    const fontColor = (cf?.fontColor !== undefined ? rgb(cf.fontColor) : undefined) ?? rgb(font?.color) ?? '0 0 0';
    out.push('q');
    out.push(`${n(clipLeft)} ${n(topEdge - height)} ${n(clipRight - clipLeft)} ${n(height)} re W n`);
    out.push(`${fontColor} rg`);
    lines.forEach((line, lineIndex) => {
      const lineWidth = measure(line, size, bold);
      const startX =
        horizontal === 'right'
          ? x(column) + width - pad - lineWidth
          : horizontal === 'center'
            ? x(column) + iconSpace + (width - iconSpace - lineWidth) / 2
            : x(column) + pad + iconSpace + (alignment?.indent ?? 0) * 3 * scale;
      out.push(`BT /F${faceIndex + 1} ${n(size)} Tf ${n(startX)} ${n(firstBaseline - lineIndex * lineHeight)} Td ${literal(line)} Tj ET`);
      if (font?.underline === true || cf?.underline === true) {
        out.push(`${fontColor} RG ${n(size * 0.06)} w ${n(startX)} ${n(firstBaseline - lineIndex * lineHeight - size * 0.12)} m ${n(startX + lineWidth)} ${n(firstBaseline - lineIndex * lineHeight - size * 0.12)} l S`);
      }
    });
    out.push('Q');
  }

  // In-cell vector sparklines.
  if (sheet.sparklines !== undefined && sheet.sparklines.length > 0) {
    drawPageSparklines(out, workbook, sheet, columns.tracks, rows.tracks, x, y, scale);
  }

  // Vector charts anchored on this page.
  if (sheet.charts !== undefined && sheet.charts.length > 0) {
    drawPageCharts(
      out,
      workbook,
      sheet,
      page,
      originX + headingWidth,
      originY - headingHeight,
      scale,
      left,
      paperHeight - top,
      printableWidth,
      printableHeight,
    );
  }

  // Shapes and bitmap images anchored on this page.
  if (sheet.drawings !== undefined && sheet.drawings.length > 0) {
    drawPageDrawings(
      out,
      sheet,
      page,
      originX + headingWidth,
      originY - headingHeight,
      scale,
      left,
      paperHeight - top,
      printableWidth,
      printableHeight,
      imageNames,
    );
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
// Cell borders & vector charts
// ---------------------------------------------------------------------------

/** English Metric Units per PDF point (914400 EMU/in ÷ 72 pt/in). */
const EMU_PER_POINT = 12_700;

/** PDF RGB palette matching the UI chart palette. */
const PDF_CHART_PALETTE = [
  '0.298 0.471 0.659', // #4c78a8
  '0.961 0.522 0.094', // #f58518
  '0.894 0.341 0.337', // #e45756
  '0.447 0.718 0.698', // #72b7b2
  '0.329 0.635 0.294', // #54a24b
  '0.933 0.792 0.231', // #eeca3b
  '0.698 0.475 0.635', // #b279a2
];

function borderStrokeSpec(
  edge: BorderEdgeModel | undefined,
  scale: number,
): { width: number; dash: string; double: boolean; color: string } | undefined {
  const style = edge?.style;
  if (style === undefined || style === 'none') return undefined;
  const color = rgb(edge?.color) ?? '0 0 0';
  switch (style) {
    case 'hair':
      return { width: 0.35 * scale, dash: '[] 0 d', double: false, color };
    case 'thin':
      return { width: 0.6 * scale, dash: '[] 0 d', double: false, color };
    case 'medium':
      return { width: 1.2 * scale, dash: '[] 0 d', double: false, color };
    case 'thick':
      return { width: 2.0 * scale, dash: '[] 0 d', double: false, color };
    case 'dashed':
      return { width: 0.6 * scale, dash: `[${n(3 * scale)} ${n(2 * scale)}] 0 d`, double: false, color };
    case 'mediumDashed':
      return { width: 1.2 * scale, dash: `[${n(4 * scale)} ${n(2 * scale)}] 0 d`, double: false, color };
    case 'dotted':
      return { width: 0.6 * scale, dash: `[${n(1 * scale)} ${n(1.5 * scale)}] 0 d`, double: false, color };
    case 'dashDot':
    case 'slantDashDot':
      return { width: 0.6 * scale, dash: `[${n(4 * scale)} ${n(1.5 * scale)} ${n(1 * scale)} ${n(1.5 * scale)}] 0 d`, double: false, color };
    case 'mediumDashDot':
      return { width: 1.2 * scale, dash: `[${n(4 * scale)} ${n(1.5 * scale)} ${n(1 * scale)} ${n(1.5 * scale)}] 0 d`, double: false, color };
    case 'dashDotDot':
      return { width: 0.6 * scale, dash: `[${n(4 * scale)} ${n(1.2 * scale)} ${n(1 * scale)} ${n(1.2 * scale)} ${n(1 * scale)} ${n(1.2 * scale)}] 0 d`, double: false, color };
    case 'mediumDashDotDot':
      return { width: 1.2 * scale, dash: `[${n(4 * scale)} ${n(1.2 * scale)} ${n(1 * scale)} ${n(1.2 * scale)} ${n(1 * scale)} ${n(1.2 * scale)}] 0 d`, double: false, color };
    case 'double':
      return { width: 0.45 * scale, dash: '[] 0 d', double: true, color };
    default:
      return { width: 0.6 * scale, dash: '[] 0 d', double: false, color };
  }
}

function strokeBorderLine(
  out: string[],
  spec: { width: number; dash: string; double: boolean; color: string },
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  nx: number,
  ny: number,
  scale: number,
): void {
  out.push(`${spec.color} RG ${n(spec.width)} w ${spec.dash}`);
  if (!spec.double) {
    out.push(`${n(x1)} ${n(y1)} m ${n(x2)} ${n(y2)} l S`);
    return;
  }
  const off = 0.75 * scale;
  out.push(`${n(x1 - nx * off)} ${n(y1 - ny * off)} m ${n(x2 - nx * off)} ${n(y2 - ny * off)} l S`);
  out.push(`${n(x1 + nx * off)} ${n(y1 + ny * off)} m ${n(x2 + nx * off)} ${n(y2 + ny * off)} l S`);
}

function drawCellBorders(
  out: string[],
  workbook: WorkbookModel,
  sheet: SheetModel,
  cells: readonly { cell: CellModel; column: Track; row: Track; width: number; height: number }[],
  x: (track: Track) => number,
  y: (track: Track) => number,
  scale: number,
): void {
  let opened = false;
  const open = (): void => {
    if (!opened) {
      out.push('q');
      opened = true;
    }
  };
  for (const { cell, column, row, width, height } of cells) {
    const styleIdx = cell.s ?? sheet.rowStyles?.get(row.index) ?? sheet.colStyles?.get(column.index);
    const border = resolveStyle(workbook, styleIdx).border;
    if (border === undefined) continue;
    const leftX = x(column);
    const rightX = leftX + width;
    const topY = y(row);
    const bottomY = topY - height;

    const top = borderStrokeSpec(border.top, scale);
    if (top !== undefined) {
      open();
      strokeBorderLine(out, top, leftX, topY, rightX, topY, 0, 1, scale);
    }
    const bottom = borderStrokeSpec(border.bottom, scale);
    if (bottom !== undefined) {
      open();
      strokeBorderLine(out, bottom, leftX, bottomY, rightX, bottomY, 0, 1, scale);
    }
    const leftSpec = borderStrokeSpec(border.left, scale);
    if (leftSpec !== undefined) {
      open();
      strokeBorderLine(out, leftSpec, leftX, topY, leftX, bottomY, 1, 0, scale);
    }
    const rightSpec = borderStrokeSpec(border.right, scale);
    if (rightSpec !== undefined) {
      open();
      strokeBorderLine(out, rightSpec, rightX, topY, rightX, bottomY, 1, 0, scale);
    }
  }
  if (opened) out.push('Q');
}

function resolveRefValues(workbook: WorkbookModel, fallbackSheet: SheetModel, ref: string | undefined): CellModel[] {
  if (ref === undefined || ref.trim() === '') return [];
  const trimmed = ref.trim();
  let targetSheet: SheetModel | undefined = fallbackSheet;
  let rangeText = trimmed;
  const bang = trimmed.lastIndexOf('!');
  if (bang >= 0) {
    let sheetName = trimmed.slice(0, bang).trim();
    if (sheetName.startsWith("'") && sheetName.endsWith("'")) {
      sheetName = sheetName.slice(1, -1).replace(/''/g, "'");
    }
    targetSheet = sheetByName(workbook, sheetName);
    rangeText = trimmed.slice(bang + 1).trim();
  }
  if (targetSheet === undefined) return [];
  const parsed = parseRange(rangeText);
  if (parsed === undefined) return [];
  const list: CellModel[] = [];
  forEachCellInRange(parsed, (coord) => {
    const cell = targetSheet!.cells.get(toCellKey(coord));
    list.push(cell ?? { t: 'z' });
  });
  return list;
}

function offsetBetweenCols(sheet: SheetModel, fromCol: number, toCol: number): number {
  if (toCol === fromCol) return 0;
  let total = 0;
  if (toCol > fromCol) {
    for (let c = fromCol; c < toCol; c += 1) total += columnWidthPoints(sheet, c);
  } else {
    for (let c = toCol; c < fromCol; c += 1) total -= columnWidthPoints(sheet, c);
  }
  return total;
}

function offsetBetweenRows(sheet: SheetModel, fromRow: number, toRow: number): number {
  if (toRow === fromRow) return 0;
  let total = 0;
  if (toRow > fromRow) {
    for (let r = fromRow; r < toRow; r += 1) total += rowHeightPoints(sheet, r);
  } else {
    for (let r = toRow; r < fromRow; r += 1) total -= rowHeightPoints(sheet, r);
  }
  return total;
}

function chartRectOnPage(
  sheet: SheetModel,
  page: PrintPage,
  chart: ChartModel,
  gridOriginX: number,
  gridOriginY: number,
  scale: number,
): { x: number; y: number; w: number; h: number } {
  const titleColsW =
    page.titleColumns === undefined
      ? 0
      : offsetBetweenCols(sheet, page.titleColumns.start, page.titleColumns.end + 1) * scale;
  const titleRowsH =
    page.titleRows === undefined
      ? 0
      : offsetBetweenRows(sheet, page.titleRows.start, page.titleRows.end + 1) * scale;

  const anchor = chart.anchor;
  const fromX =
    gridOriginX +
    titleColsW +
    (offsetBetweenCols(sheet, page.range.start.col, anchor.from.col) + anchor.from.colOff / EMU_PER_POINT) * scale;
  const fromTopY =
    gridOriginY -
    titleRowsH -
    (offsetBetweenRows(sheet, page.range.start.row, anchor.from.row) + anchor.from.rowOff / EMU_PER_POINT) * scale;

  let width: number;
  let height: number;
  if (anchor.kind === 'twoCell' && anchor.to !== undefined) {
    const toX =
      gridOriginX +
      titleColsW +
      (offsetBetweenCols(sheet, page.range.start.col, anchor.to.col) + anchor.to.colOff / EMU_PER_POINT) * scale;
    const toTopY =
      gridOriginY -
      titleRowsH -
      (offsetBetweenRows(sheet, page.range.start.row, anchor.to.row) + anchor.to.rowOff / EMU_PER_POINT) * scale;
    width = Math.max(40, toX - fromX);
    height = Math.max(30, fromTopY - toTopY);
  } else {
    width = Math.max(40, ((anchor.ext?.cx ?? 5_400_000) / EMU_PER_POINT) * scale);
    height = Math.max(30, ((anchor.ext?.cy ?? 2_743_200) / EMU_PER_POINT) * scale);
  }
  return { x: fromX, y: fromTopY - height, w: width, h: height };
}

function pdfRegression(values: readonly number[]): { slope: number; intercept: number } | undefined {
  const count = values.length;
  if (count < 2) return undefined;
  let sumX = 0;
  let sumY = 0;
  let sumXY = 0;
  let sumXX = 0;
  for (let i = 0; i < count; i += 1) {
    const v = values[i] ?? 0;
    sumX += i;
    sumY += v;
    sumXY += i * v;
    sumXX += i * i;
  }
  const denom = count * sumXX - sumX * sumX;
  if (denom === 0) return undefined;
  const slope = (count * sumXY - sumX * sumY) / denom;
  const intercept = (sumY - slope * sumX) / count;
  return { slope, intercept };
}

function drawPageCharts(
  out: string[],
  workbook: WorkbookModel,
  sheet: SheetModel,
  page: PrintPage,
  gridOriginX: number,
  gridOriginY: number,
  scale: number,
  printLeft: number,
  printTop: number,
  printWidth: number,
  printHeight: number,
): void {
  const printBottom = printTop - printHeight;
  const printRight = printLeft + printWidth;

  for (const chart of sheet.charts ?? []) {
    const rect = chartRectOnPage(sheet, page, chart, gridOriginX, gridOriginY, scale);
    // Skip charts that do not intersect this page's printable area.
    if (rect.x + rect.w <= printLeft || rect.x >= printRight || rect.y + rect.h <= printBottom || rect.y >= printTop) {
      continue;
    }

    const resolved = chart.series.map((ser, idx) => {
      const vals = resolveRefValues(workbook, sheet, ser.values).map((c) => cellNumericValue(c) ?? 0);
      const cats = resolveRefValues(workbook, sheet, ser.categories).map((c) => cellDisplayText(c));
      const xVals = resolveRefValues(workbook, sheet, ser.xValues).map((c) => cellNumericValue(c) ?? 0);
      let label = ser.title ?? `S${idx + 1}`;
      if (ser.title !== undefined && ser.title.includes('!')) {
        const refCells = resolveRefValues(workbook, sheet, ser.title);
        if (refCells[0] !== undefined) {
          const text = cellDisplayText(refCells[0]);
          if (text !== '') label = text;
        }
      }
      return { label, values: vals, categories: cats, xValues: xVals };
    });

    out.push('q');
    // Clip to printable area and chart frame.
    out.push(`${n(printLeft)} ${n(printBottom)} ${n(printWidth)} ${n(printHeight)} re W n`);
    out.push(`${n(rect.x)} ${n(rect.y)} ${n(rect.w)} ${n(rect.h)} re W n`);
    // White panel + light border.
    out.push(`1 1 1 rg ${n(rect.x)} ${n(rect.y)} ${n(rect.w)} ${n(rect.h)} re f`);
    out.push(`0.816 0.843 0.871 RG 0.75 w [] 0 d ${n(rect.x + 0.4)} ${n(rect.y + 0.4)} ${n(rect.w - 0.8)} ${n(rect.h - 0.8)} re S`);

    const padTop = chart.title ? 20 * scale : 8 * scale;
    const padBottom = 16 * scale;
    const padLeft = 18 * scale;
    const padRight = chart.showLegend ? Math.min(rect.w * 0.3, 68 * scale) : 10 * scale;
    const plotX = rect.x + padLeft;
    const plotY = rect.y + padBottom;
    const plotW = Math.max(12, rect.w - padLeft - padRight);
    const plotH = Math.max(12, rect.h - padTop - padBottom);

    // Chart title.
    if (chart.title !== undefined && chart.title !== '') {
      const titleSize = Math.max(6, 10 * scale);
      const bytes = toWinAnsi(chart.title);
      const tw = measure(bytes, titleSize, true);
      out.push(
        `0.11 0.122 0.137 rg BT /F2 ${n(titleSize)} Tf ${n(rect.x + (rect.w - tw) / 2)} ${n(rect.y + rect.h - padTop * 0.7)} Td ${literal(bytes)} Tj ET`,
      );
    }

    const type = chart.type ?? 'col';
    const grouping = chart.grouping ?? 'clustered';
    const isStacked = grouping === 'stacked' || grouping === 'percentStacked';
    const showLabels = chart.showDataLabels === true;
    const showTrend = chart.trendline === true;

    if (type === 'pie' || type === 'doughnut') {
      const vals = (resolved[0]?.values ?? []).map((v) => Math.max(0, v));
      const total = vals.reduce((acc, v) => acc + v, 0) || 1;
      const cx = plotX + plotW / 2;
      const cy = plotY + plotH / 2;
      const radius = Math.max(6, Math.min(plotW, plotH) * 0.44);
      let startAngle = Math.PI / 2;
      vals.forEach((v, idx) => {
        const sweep = (v / total) * Math.PI * 2;
        if (sweep <= 0) return;
        const steps = Math.max(8, Math.ceil((sweep / (Math.PI * 2)) * 48));
        const color = PDF_CHART_PALETTE[idx % PDF_CHART_PALETTE.length]!;
        const parts = [`${color} rg ${n(cx)} ${n(cy)} m`];
        for (let s = 0; s <= steps; s += 1) {
          const angle = startAngle - (sweep * s) / steps;
          parts.push(`${n(cx + Math.cos(angle) * radius)} ${n(cy + Math.sin(angle) * radius)} l`);
        }
        parts.push('h f');
        out.push(parts.join(' '));
        startAngle -= sweep;
      });
      if (type === 'doughnut') {
        const innerR = radius * 0.5;
        const steps = 36;
        const parts = [`1 1 1 rg ${n(cx + innerR)} ${n(cy)} m`];
        for (let s = 1; s <= steps; s += 1) {
          const angle = (s / steps) * Math.PI * 2;
          parts.push(`${n(cx + Math.cos(angle) * innerR)} ${n(cy + Math.sin(angle) * innerR)} l`);
        }
        parts.push('h f');
        out.push(parts.join(' '));
      }
    } else if (type === 'line' || type === 'area' || type === 'scatter') {
      // Axes.
      out.push(`0.773 0.792 0.827 RG 0.6 w [] 0 d ${n(plotX)} ${n(plotY)} m ${n(plotX + plotW)} ${n(plotY)} l ${n(plotX)} ${n(plotY)} m ${n(plotX)} ${n(plotY + plotH)} l S`);
      const cats = Math.max(1, ...resolved.map((s) => s.values.length));
      const totals = Array.from({ length: cats }, (_, cat) =>
        resolved.reduce((acc, s) => acc + Math.max(0, s.values[cat] ?? 0), 0),
      );
      const cumulative = new Array<number>(cats).fill(0);
      const plottedSeries = resolved.map((s) =>
        Array.from({ length: cats }, (_, cat) => {
          const raw = s.values[cat] ?? 0;
          if (!isStacked || type === 'scatter') return raw;
          const share = grouping === 'percentStacked' ? Math.max(0, raw) / (totals[cat] || 1) : Math.max(0, raw);
          cumulative[cat] = (cumulative[cat] ?? 0) + share;
          return cumulative[cat]!;
        }),
      );
      const allY = plottedSeries.flat();
      const maxY = grouping === 'percentStacked' && type !== 'scatter' ? 1 : Math.max(1, ...allY);
      const minY = isStacked && type !== 'scatter' ? 0 : Math.min(0, ...allY);
      const spanY = maxY - minY || 1;
      const allX = type === 'scatter' ? resolved.flatMap((s) => s.xValues) : [];
      const minX = allX.length > 0 ? Math.min(...allX) : 0;
      const maxX = allX.length > 0 ? Math.max(...allX) : Math.max(1, cats - 1);
      const spanX = maxX - minX || 1;

      resolved.forEach((s, seriesIndex) => {
        const color = PDF_CHART_PALETTE[seriesIndex % PDF_CHART_PALETTE.length]!;
        const ys = plottedSeries[seriesIndex]!;
        const pts = ys.map((val, i) => {
          const xv = type === 'scatter' ? (s.xValues[i] ?? i) : i;
          const px =
            type === 'scatter'
              ? plotX + ((xv - minX) / spanX) * plotW
              : plotX + (cats === 1 ? plotW / 2 : (i / (cats - 1)) * plotW);
          const py = plotY + ((val - minY) / spanY) * plotH;
          return { px, py, raw: s.values[i] ?? 0 };
        });
        if (pts.length === 0) return;
        if (type === 'area') {
          const poly = [`${color} rg ${n(plotX)} ${n(plotY)} m`];
          for (const pt of pts) poly.push(`${n(pt.px)} ${n(pt.py)} l`);
          poly.push(`${n(pts[pts.length - 1]!.px)} ${n(plotY)} l h f`);
          out.push(poly.join(' '));
        }
        const strokeParts = [`${color} RG ${n(1.4 * scale)} w [] 0 d ${n(pts[0]!.px)} ${n(pts[0]!.py)} m`];
        for (let i = 1; i < pts.length; i += 1) strokeParts.push(`${n(pts[i]!.px)} ${n(pts[i]!.py)} l`);
        strokeParts.push('S');
        out.push(strokeParts.join(' '));
        if (showLabels) {
          const lblSize = Math.max(5, 6.5 * scale);
          for (const pt of pts) {
            const bytes = toWinAnsi(String(Number(pt.raw.toFixed(2))));
            const lw = measure(bytes, lblSize, false);
            out.push(`0.11 0.122 0.137 rg BT /F1 ${n(lblSize)} Tf ${n(pt.px - lw / 2)} ${n(pt.py + 2.5 * scale)} Td ${literal(bytes)} Tj ET`);
          }
        }
        if (showTrend && !isStacked) {
          const fit = pdfRegression(s.values);
          if (fit !== undefined) {
            const y1 = plotY + ((fit.intercept - minY) / spanY) * plotH;
            const y2 = plotY + ((fit.intercept + fit.slope * (s.values.length - 1) - minY) / spanY) * plotH;
            out.push(`${color} RG ${n(1 * scale)} w [${n(3 * scale)} ${n(2 * scale)}] 0 d ${n(plotX)} ${n(y1)} m ${n(plotX + plotW)} ${n(y2)} l S`);
          }
        }
      });
    } else {
      // Column / Bar (and fallback for radar/bubble/surface).
      const horizontal = type === 'bar';
      out.push(`0.773 0.792 0.827 RG 0.6 w [] 0 d ${n(plotX)} ${n(plotY)} m ${n(plotX + plotW)} ${n(plotY)} l ${n(plotX)} ${n(plotY)} m ${n(plotX)} ${n(plotY + plotH)} l S`);
      const group = Math.max(1, ...resolved.map((s) => Math.max(s.categories.length, s.values.length)));
      const catTotals = Array.from({ length: group }, (_, cat) =>
        resolved.reduce((acc, s) => acc + Math.max(0, s.values[cat] ?? 0), 0),
      );
      const max =
        grouping === 'percentStacked'
          ? 1
          : isStacked
            ? Math.max(1, ...catTotals)
            : Math.max(1, ...resolved.flatMap((s) => s.values));

      for (let cat = 0; cat < group; cat += 1) {
        const total = catTotals[cat] || 1;
        let stackOffset = 0;
        resolved.forEach((s, seriesIndex) => {
          const rawVal = s.values[cat] ?? 0;
          const val = grouping === 'percentStacked' ? Math.max(0, rawVal) / total : Math.max(0, rawVal);
          const color = PDF_CHART_PALETTE[seriesIndex % PDF_CHART_PALETTE.length]!;
          if (horizontal) {
            const slot = plotH / group;
            const barH = isStacked ? slot * 0.65 : slot / (resolved.length + 1);
            const barY = isStacked
              ? plotY + plotH - (cat + 1) * slot + (slot - barH) / 2
              : plotY + plotH - cat * slot - (seriesIndex + 1) * barH - barH * 0.4;
            const startX = isStacked ? plotX + (stackOffset / max) * plotW : plotX;
            const barW = (val / max) * plotW;
            if (isStacked) stackOffset += val;
            out.push(`${color} rg ${n(startX)} ${n(barY)} ${n(barW)} ${n(Math.max(1.5, isStacked ? barH : barH * 0.8))} re f`);
            if (showLabels) {
              const lblSize = Math.max(5, 6.5 * scale);
              const text = grouping === 'percentStacked' ? `${Math.round(val * 100)}%` : String(Number(rawVal.toFixed(2)));
              const bytes = toWinAnsi(text);
              out.push(`0.11 0.122 0.137 rg BT /F1 ${n(lblSize)} Tf ${n(startX + barW + 2)} ${n(barY + 1)} Td ${literal(bytes)} Tj ET`);
            }
          } else {
            const slot = plotW / group;
            const barW = isStacked ? slot * 0.65 : slot / (resolved.length + 1);
            const barX = isStacked
              ? plotX + cat * slot + (slot - barW) / 2
              : plotX + cat * slot + seriesIndex * barW + barW / 2;
            const barH = (val / max) * plotH;
            const startY = isStacked ? plotY + (stackOffset / max) * plotH : plotY;
            if (isStacked) stackOffset += val;
            const drawW = Math.max(1.5, isStacked ? barW : barW * 0.8);
            out.push(`${color} rg ${n(barX)} ${n(startY)} ${n(drawW)} ${n(barH)} re f`);
            if (showLabels) {
              const lblSize = Math.max(5, 6.5 * scale);
              const text = grouping === 'percentStacked' ? `${Math.round(val * 100)}%` : String(Number(rawVal.toFixed(2)));
              const bytes = toWinAnsi(text);
              const lw = measure(bytes, lblSize, false);
              out.push(`0.11 0.122 0.137 rg BT /F1 ${n(lblSize)} Tf ${n(barX + (drawW - lw) / 2)} ${n(startY + barH + 2 * scale)} Td ${literal(bytes)} Tj ET`);
            }
          }
        });
      }
      if (showTrend && !horizontal && !isStacked) {
        const slot = plotW / group;
        resolved.forEach((s, seriesIndex) => {
          const fit = pdfRegression(s.values);
          if (fit === undefined) return;
          const color = PDF_CHART_PALETTE[seriesIndex % PDF_CHART_PALETTE.length]!;
          const x1 = plotX + slot / 2;
          const x2 = plotX + (group - 1) * slot + slot / 2;
          const y1 = plotY + (Math.max(0, fit.intercept) / max) * plotH;
          const y2 = plotY + (Math.max(0, fit.intercept + fit.slope * (s.values.length - 1)) / max) * plotH;
          out.push(`${color} RG ${n(1 * scale)} w [${n(3 * scale)} ${n(2 * scale)}] 0 d ${n(x1)} ${n(y1)} m ${n(x2)} ${n(y2)} l S`);
        });
      }
    }

    // Legend.
    if (chart.showLegend && resolved.length > 0) {
      const legX = plotX + plotW + 6 * scale;
      let legY = rect.y + rect.h - padTop - 4 * scale;
      const legSize = Math.max(5, 7 * scale);
      resolved.forEach((s, idx) => {
        const color = PDF_CHART_PALETTE[idx % PDF_CHART_PALETTE.length]!;
        const box = 5 * scale;
        out.push(`${color} rg ${n(legX)} ${n(legY - box + 1)} ${n(box)} ${n(box)} re f`);
        const bytes = toWinAnsi(s.label.slice(0, 14));
        out.push(`0.2 0.22 0.25 rg BT /F1 ${n(legSize)} Tf ${n(legX + box + 3 * scale)} ${n(legY - box + 1.5)} Td ${literal(bytes)} Tj ET`);
        legY -= 11 * scale;
      });
    }

    out.push('Q');
  }
}

function drawPageSparklines(
  out: string[],
  workbook: WorkbookModel,
  sheet: SheetModel,
  colTracks: readonly Track[],
  rowTracks: readonly Track[],
  x: (track: Track) => number,
  y: (track: Track) => number,
  scale: number,
): void {
  const sparklines = sheet.sparklines ?? [];
  if (sparklines.length === 0) return;
  const colByIdx = new Map(colTracks.map((t) => [t.index, t]));
  const rowByIdx = new Map(rowTracks.map((t) => [t.index, t]));
  const byCell = new Map(sparklines.map((s) => [s.cell.toUpperCase(), s]));

  for (const row of rowTracks) {
    for (const col of colTracks) {
      const key = toCellKey({ row: row.index, col: col.index });
      const spk = byCell.get(key);
      if (spk === undefined) continue;
      const colTrack = colByIdx.get(col.index);
      const rowTrack = rowByIdx.get(row.index);
      if (colTrack === undefined || rowTrack === undefined) continue;
      const values = resolveSparklineValues(workbook, sheet, spk);
      const nums = values.filter((v): v is number => v !== null);
      if (nums.length === 0) continue;

      const padX = Math.min(2 * scale, colTrack.size * 0.12);
      const padY = Math.min(2 * scale, rowTrack.size * 0.15);
      const left = x(colTrack) + padX;
      const bottom = y(rowTrack) - rowTrack.size + padY;
      const w = Math.max(2, colTrack.size - 2 * padX);
      const h = Math.max(2, rowTrack.size - 2 * padY);
      const mainRgb = rgb(spk.color ?? '0B6E4F') ?? '0.043 0.431 0.310';
      const negRgb = rgb(spk.negativeColor ?? 'D14343') ?? '0.820 0.263 0.263';
      const min = Math.min(...nums);
      const max = Math.max(...nums);
      const span = max === min ? 1 : max - min;

      out.push('q');
      if (spk.type === 'line') {
        out.push(`${mainRgb} RG ${n(0.9 * scale)} w [] 0 d`);
        let started = false;
        const stepX = values.length > 1 ? w / (values.length - 1) : 0;
        values.forEach((val, idx) => {
          if (val === null) {
            started = false;
            return;
          }
          const px = left + idx * stepX;
          const py = bottom + ((val - min) / span) * h;
          out.push(`${n(px)} ${n(py)} ${started ? 'l' : 'm'}`);
          started = true;
        });
        out.push('S');
      } else {
        const slot = w / values.length;
        const barW = Math.max(0.8, slot * 0.72);
        const zeroFrac = spk.type === 'winLoss' ? 0.5 : min >= 0 ? 0 : max <= 0 ? 1 : -min / span;
        const zeroY = bottom + zeroFrac * h;
        values.forEach((val, idx) => {
          if (val === null) return;
          const bx = left + idx * slot + (slot - barW) / 2;
          const color = val < 0 ? negRgb : mainRgb;
          if (spk.type === 'winLoss') {
            const bh = h * 0.44;
            const by = val >= 0 ? zeroY : zeroY - bh;
            out.push(`${color} rg ${n(bx)} ${n(by)} ${n(barW)} ${n(bh)} re f`);
          } else {
            const py = bottom + ((val - min) / span) * h;
            const by = Math.min(zeroY, py);
            const bh = Math.max(0.8, Math.abs(py - zeroY));
            out.push(`${color} rg ${n(bx)} ${n(by)} ${n(barW)} ${n(bh)} re f`);
          }
        });
      }
      out.push('Q');
    }
  }
}

function drawPageDrawings(
  out: string[],
  sheet: SheetModel,
  page: PrintPage,
  gridOriginX: number,
  gridOriginY: number,
  scale: number,
  clipLeft: number,
  clipTop: number,
  clipW: number,
  clipH: number,
  imageNames: ReadonlyMap<string, string>,
): void {
  for (const drawing of sheet.drawings ?? []) {
    const rect = chartRectOnPage(
      sheet,
      page,
      { id: drawing.id, showLegend: false, series: [], anchor: drawing.anchor, editable: false },
      gridOriginX,
      gridOriginY,
      scale,
    );
    if (
      rect.x + rect.w <= clipLeft ||
      rect.x >= clipLeft + clipW ||
      rect.y + rect.h <= clipTop - clipH ||
      rect.y >= clipTop
    ) {
      continue;
    }
    out.push('q');
    out.push(`${n(clipLeft)} ${n(clipTop - clipH)} ${n(clipW)} ${n(clipH)} re W n`);

    if (drawing.kind === 'image') {
      const imName = imageNames.get(drawing.id);
      if (imName !== undefined) {
        out.push(`q ${n(rect.w)} 0 0 ${n(rect.h)} ${n(rect.x)} ${n(rect.y)} cm /${imName} Do Q`);
      } else {
        out.push(`0.94 0.95 0.97 rg 0.72 0.75 0.80 RG 0.8 w ${n(rect.x)} ${n(rect.y)} ${n(rect.w)} ${n(rect.h)} re B`);
        const label = toWinAnsi(drawing.description || drawing.name || 'Image');
        const fs = Math.max(6, 9 * scale);
        const lw = measure(label, fs, false);
        out.push(`0.35 0.39 0.44 rg BT /F1 ${n(fs)} Tf ${n(rect.x + (rect.w - lw) / 2)} ${n(rect.y + (rect.h - fs) / 2)} Td ${literal(label)} Tj ET`);
      }
    } else if (drawing.shape !== undefined) {
      const fillRgb = rgb(drawing.shape.fill ?? '4472C4') ?? '0.267 0.447 0.769';
      const strokeRgb = rgb(drawing.shape.line ?? '2F5597') ?? '0.184 0.333 0.592';
      const lw = Math.max(0.6, ((drawing.shape.lineWidth ?? 12_700) / 12_700) * scale);
      out.push(`${fillRgb} rg ${strokeRgb} RG ${n(lw)} w`);
      if (drawing.shape.preset === 'ellipse') {
        const cx = rect.x + rect.w / 2;
        const cy = rect.y + rect.h / 2;
        const rx = rect.w / 2;
        const ry = rect.h / 2;
        const k = 0.55228475;
        out.push(
          `${n(cx + rx)} ${n(cy)} m ` +
            `${n(cx + rx)} ${n(cy + ry * k)} ${n(cx + rx * k)} ${n(cy + ry)} ${n(cx)} ${n(cy + ry)} c ` +
            `${n(cx - rx * k)} ${n(cy + ry)} ${n(cx - rx)} ${n(cy + ry * k)} ${n(cx - rx)} ${n(cy)} c ` +
            `${n(cx - rx)} ${n(cy - ry * k)} ${n(cx - rx * k)} ${n(cy - ry)} ${n(cx)} ${n(cy - ry)} c ` +
            `${n(cx + rx * k)} ${n(cy - ry)} ${n(cx + rx)} ${n(cy - ry * k)} ${n(cx + rx)} ${n(cy)} c B`,
        );
      } else if (drawing.shape.preset === 'triangle') {
        out.push(`${n(rect.x + rect.w / 2)} ${n(rect.y + rect.h)} m ${n(rect.x)} ${n(rect.y)} l ${n(rect.x + rect.w)} ${n(rect.y)} l h B`);
      } else if (drawing.shape.preset === 'diamond') {
        const cx = rect.x + rect.w / 2;
        const cy = rect.y + rect.h / 2;
        out.push(`${n(cx)} ${n(rect.y + rect.h)} m ${n(rect.x + rect.w)} ${n(cy)} l ${n(cx)} ${n(rect.y)} l ${n(rect.x)} ${n(cy)} l h B`);
      } else {
        out.push(`${n(rect.x)} ${n(rect.y)} ${n(rect.w)} ${n(rect.h)} re B`);
      }
      if (drawing.shape.text !== undefined && drawing.shape.text !== '') {
        const textBytes = toWinAnsi(drawing.shape.text);
        const fs = Math.max(6, 10 * scale);
        const tw = measure(textBytes, fs, true);
        out.push(`1 1 1 rg BT /F2 ${n(fs)} Tf ${n(rect.x + (rect.w - tw) / 2)} ${n(rect.y + (rect.h - fs) / 2 + fs * 0.2)} Td ${literal(textBytes)} Tj ET`);
      }
    }
    out.push('Q');
  }
}

/** Draws a vector conditional-formatting icon inside a cell. */
function drawCellIconSet(
  out: string[],
  iconSet: ConditionalFormatIconSet,
  iconIndex: number,
  bx: number,
  by: number,
  size: number,
): void {
  const red = '0.82 0.26 0.26';
  const amber = '0.92 0.68 0.14';
  const green = '0.13 0.59 0.33';
  const muted = '0.80 0.83 0.87';
  const cx = bx + size / 2;
  const cy = by + size / 2;
  const r = size * 0.42;

  out.push('q');
  if (iconSet === '3TrafficLights1') {
    const color = iconIndex === 0 ? red : iconIndex === 1 ? amber : green;
    const k = 0.55228475;
    out.push(
      `${color} rg ${n(cx + r)} ${n(cy)} m ` +
        `${n(cx + r)} ${n(cy + r * k)} ${n(cx + r * k)} ${n(cy + r)} ${n(cx)} ${n(cy + r)} c ` +
        `${n(cx - r * k)} ${n(cy + r)} ${n(cx - r)} ${n(cy + r * k)} ${n(cx - r)} ${n(cy)} c ` +
        `${n(cx - r)} ${n(cy - r * k)} ${n(cx - r * k)} ${n(cy - r)} ${n(cx)} ${n(cy - r)} c ` +
        `${n(cx + r * k)} ${n(cy - r)} ${n(cx + r)} ${n(cy - r * k)} ${n(cx + r)} ${n(cy)} c f`,
    );
  } else if (iconSet === '3Arrows' || iconSet === '4Arrows') {
    const isHigh = iconSet === '4Arrows' ? iconIndex >= 2 : iconIndex === 2;
    const isLow = iconIndex === 0;
    const color = isLow ? red : isHigh ? green : amber;
    out.push(`${color} rg`);
    if (isLow) {
      out.push(`${n(cx)} ${n(by + 0.5)} m ${n(bx + size * 0.15)} ${n(by + size * 0.85)} l ${n(bx + size * 0.85)} ${n(by + size * 0.85)} l h f`);
    } else if (isHigh) {
      out.push(`${n(cx)} ${n(by + size - 0.5)} m ${n(bx + size * 0.15)} ${n(by + size * 0.15)} l ${n(bx + size * 0.85)} ${n(by + size * 0.15)} l h f`);
    } else {
      out.push(`${n(bx + size - 0.5)} ${n(cy)} m ${n(bx + size * 0.15)} ${n(by + size * 0.82)} l ${n(bx + size * 0.15)} ${n(by + size * 0.18)} l h f`);
    }
  } else if (iconSet === '3Flags') {
    const color = iconIndex === 0 ? red : iconIndex === 1 ? amber : green;
    out.push(`0.35 0.38 0.42 RG 0.7 w ${n(bx + size * 0.2)} ${n(by + 0.5)} m ${n(bx + size * 0.2)} ${n(by + size - 0.5)} l S`);
    out.push(`${color} rg ${n(bx + size * 0.2)} ${n(by + size - 0.5)} m ${n(bx + size * 0.9)} ${n(by + size * 0.72)} l ${n(bx + size * 0.2)} ${n(by + size * 0.42)} l h f`);
  } else if (iconSet === '3Stars') {
    const color = iconIndex === 0 ? muted : amber;
    out.push(`${color} rg ${n(cx)} ${n(by + size - 0.3)} m ${n(bx + size * 0.85)} ${n(by + size * 0.2)} l ${n(bx + size * 0.12)} ${n(by + size * 0.65)} l ${n(bx + size * 0.88)} ${n(by + size * 0.65)} l ${n(bx + size * 0.15)} ${n(by + size * 0.2)} l h f`);
  } else {
    // 5Rating signal bars.
    const bars = 4;
    const barW = (size / bars) * 0.72;
    const gap = size / bars;
    for (let b = 0; b < bars; b += 1) {
      const filled = b < iconIndex;
      const bh = size * ((b + 1) / bars);
      out.push(`${filled ? green : muted} rg ${n(bx + b * gap)} ${n(by)} ${n(barW)} ${n(bh)} re f`);
    }
  }
  out.push('Q');
}

const PNG_SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a] as const;
const MAX_PNG_PIXELS = 16_000_000;

function paethPredictor(a: number, b: number, c: number): number {
  const p = a + b - c;
  const pa = Math.abs(p - a);
  const pb = Math.abs(p - b);
  const pc = Math.abs(p - c);
  if (pa <= pb && pa <= pc) return a;
  return pb <= pc ? b : c;
}

/**
 * Pure-TypeScript PNG decoder for PDF XObject embedding.
 *
 * Supports non-interlaced 8-bit and 16-bit PNGs with color types 0 (grayscale),
 * 2 (RGB), 3 (indexed PLTE + tRNS), 4 (grayscale+alpha), and 6 (RGBA).
 */
export function decodePngForPdf(
  data: Uint8Array,
): { width: number; height: number; rgb: Uint8Array; alpha?: Uint8Array } | undefined {
  if (data.length < 33) return undefined;
  for (let i = 0; i < 8; i += 1) {
    if (data[i] !== PNG_SIG[i]) return undefined;
  }
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let width = 0;
  let height = 0;
  let bitDepth = 0;
  let colorType = 0;
  let interlace = 0;
  let palette: Uint8Array | undefined;
  let trns: Uint8Array | undefined;
  const idatChunks: Uint8Array[] = [];
  let idatTotal = 0;

  let offset = 8;
  while (offset + 12 <= data.length) {
    const length = view.getUint32(offset, false);
    const type = String.fromCharCode(
      data[offset + 4]!,
      data[offset + 5]!,
      data[offset + 6]!,
      data[offset + 7]!,
    );
    const payloadStart = offset + 8;
    const payloadEnd = payloadStart + length;
    if (payloadEnd + 4 > data.length) return undefined;

    if (type === 'IHDR') {
      if (length < 13) return undefined;
      width = view.getUint32(payloadStart, false);
      height = view.getUint32(payloadStart + 4, false);
      bitDepth = data[payloadStart + 8]!;
      colorType = data[payloadStart + 9]!;
      const compression = data[payloadStart + 10]!;
      const filter = data[payloadStart + 11]!;
      interlace = data[payloadStart + 12]!;
      if (compression !== 0 || filter !== 0 || interlace !== 0) return undefined;
      if (bitDepth !== 8 && bitDepth !== 16) return undefined;
      if (width <= 0 || height <= 0 || width * height > MAX_PNG_PIXELS) return undefined;
    } else if (type === 'PLTE') {
      palette = data.subarray(payloadStart, payloadEnd);
    } else if (type === 'tRNS') {
      trns = data.subarray(payloadStart, payloadEnd);
    } else if (type === 'IDAT') {
      idatChunks.push(data.subarray(payloadStart, payloadEnd));
      idatTotal += length;
    } else if (type === 'IEND') {
      break;
    }
    offset = payloadEnd + 4;
  }

  if (width === 0 || height === 0 || idatTotal === 0) return undefined;
  const channels =
    colorType === 0 ? 1 : colorType === 2 ? 3 : colorType === 3 ? 1 : colorType === 4 ? 2 : colorType === 6 ? 4 : 0;
  if (channels === 0) return undefined;
  if (colorType === 3 && (palette === undefined || bitDepth !== 8)) return undefined;

  const compressed = new Uint8Array(idatTotal);
  let pos = 0;
  for (const chunk of idatChunks) {
    compressed.set(chunk, pos);
    pos += chunk.length;
  }
  let inflated: Uint8Array;
  try {
    inflated = unzlibSync(compressed);
  } catch {
    return undefined;
  }

  const bytesPerSample = bitDepth === 16 ? 2 : 1;
  const bpp = channels * bytesPerSample;
  const stride = width * bpp;
  if (inflated.length < height * (stride + 1)) return undefined;

  const prev = new Uint8Array(stride);
  const curr = new Uint8Array(stride);
  const rgbOut = new Uint8Array(width * height * 3);
  const alphaOut = new Uint8Array(width * height);
  let hasTransparency = false;

  for (let row = 0; row < height; row += 1) {
    const rowStart = row * (stride + 1);
    const filterType = inflated[rowStart]!;
    for (let i = 0; i < stride; i += 1) {
      const raw = inflated[rowStart + 1 + i]!;
      const left = i >= bpp ? curr[i - bpp]! : 0;
      const up = prev[i]!;
      const upLeft = i >= bpp ? prev[i - bpp]! : 0;
      let val: number;
      if (filterType === 0) val = raw;
      else if (filterType === 1) val = (raw + left) & 0xff;
      else if (filterType === 2) val = (raw + up) & 0xff;
      else if (filterType === 3) val = (raw + ((left + up) >> 1)) & 0xff;
      else if (filterType === 4) val = (raw + paethPredictor(left, up, upLeft)) & 0xff;
      else return undefined;
      curr[i] = val;
    }

    for (let col = 0; col < width; col += 1) {
      const pxIdx = row * width + col;
      const dst = pxIdx * 3;
      const src = col * bpp;
      let r = 0;
      let g = 0;
      let b = 0;
      let a = 255;

      if (colorType === 0) {
        r = g = b = curr[src]!;
      } else if (colorType === 2) {
        r = curr[src]!;
        g = curr[src + bytesPerSample]!;
        b = curr[src + 2 * bytesPerSample]!;
      } else if (colorType === 3 && palette !== undefined) {
        const idx = curr[src]!;
        const pOff = idx * 3;
        r = palette[pOff] ?? 0;
        g = palette[pOff + 1] ?? 0;
        b = palette[pOff + 2] ?? 0;
        if (trns !== undefined && idx < trns.length) a = trns[idx]!;
      } else if (colorType === 4) {
        r = g = b = curr[src]!;
        a = curr[src + bytesPerSample]!;
      } else if (colorType === 6) {
        r = curr[src]!;
        g = curr[src + bytesPerSample]!;
        b = curr[src + 2 * bytesPerSample]!;
        a = curr[src + 3 * bytesPerSample]!;
      }

      rgbOut[dst] = r;
      rgbOut[dst + 1] = g;
      rgbOut[dst + 2] = b;
      alphaOut[pxIdx] = a;
      if (a < 255) hasTransparency = true;
    }

    prev.set(curr);
  }

  return hasTransparency
    ? { width, height, rgb: rgbOut, alpha: alphaOut }
    : { width, height, rgb: rgbOut };
}

function registerImageXObjects(
  chosen: readonly SheetModel[],
  add: (body: Uint8Array | string) => number,
  encode: (text: string) => Uint8Array,
): { imageNames: Map<string, string>; xObjectDict: string } {
  const imageNames = new Map<string, string>();
  const entries: string[] = [];
  let count = 0;
  const wrapStream = (dict: string, payload: Uint8Array): Uint8Array => {
    const header = encode(`${dict}\nstream\n`);
    const footer = encode('\nendstream');
    const stream = new Uint8Array(header.length + payload.length + footer.length);
    stream.set(header, 0);
    stream.set(payload, header.length);
    stream.set(footer, header.length + payload.length);
    return stream;
  };

  for (const sheet of chosen) {
    for (const drawing of sheet.drawings ?? []) {
      if (drawing.kind !== 'image' || drawing.image === undefined) continue;
      if (drawing.image.format === 'jpeg') {
        const info = sniffImage(drawing.image.data);
        if (info === undefined || info.format !== 'jpeg' || info.width <= 0 || info.height <= 0) continue;
        count += 1;
        const name = `Im${count}`;
        const data = drawing.image.data;
        const id = add(
          wrapStream(
            `<< /Type /XObject /Subtype /Image /Width ${info.width} /Height ${info.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${data.length} >>`,
            data,
          ),
        );
        imageNames.set(drawing.id, name);
        entries.push(`/${name} ${id} 0 R`);
      } else if (drawing.image.format === 'png') {
        const decoded = decodePngForPdf(drawing.image.data);
        if (decoded === undefined) continue;
        count += 1;
        const name = `Im${count}`;
        let smaskRef = '';
        if (decoded.alpha !== undefined) {
          const alphaZip = zlibSync(decoded.alpha);
          const smaskId = add(
            wrapStream(
              `<< /Type /XObject /Subtype /Image /Width ${decoded.width} /Height ${decoded.height} /ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode /Length ${alphaZip.length} >>`,
              alphaZip,
            ),
          );
          smaskRef = ` /SMask ${smaskId} 0 R`;
        }
        const rgbZip = zlibSync(decoded.rgb);
        const id = add(
          wrapStream(
            `<< /Type /XObject /Subtype /Image /Width ${decoded.width} /Height ${decoded.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode${smaskRef} /Length ${rgbZip.length} >>`,
            rgbZip,
          ),
        );
        imageNames.set(drawing.id, name);
        entries.push(`/${name} ${id} 0 R`);
      }
    }
  }
  return {
    imageNames,
    xObjectDict: entries.length === 0 ? '' : ` /XObject << ${entries.join(' ')} >>`,
  };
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
  const safe = Number.isNaN(date.getTime()) ? new Date(0) : date;
  const p = (value: number, width = 2): string => String(value).padStart(width, '0');
  return `D:${p(safe.getUTCFullYear(), 4)}${p(safe.getUTCMonth() + 1)}${p(safe.getUTCDate())}${p(safe.getUTCHours())}${p(safe.getUTCMinutes())}${p(safe.getUTCSeconds())}Z`;
}

/**
 * Encodes a PDF metadata text string (such as `/Title`).
 *
 * Plain printable ASCII stays a literal string; anything outside ASCII (such as
 * `€`, `’`, accents or non-Latin scripts) is written as UTF-16BE with a BOM so
 * viewers never misinterpret Windows-1252 bytes as PDFDocEncoding.
 *
 * @param text String to encode.
 * @returns PDF string token (`(...)` or `<FEFF...>`).
 */
function pdfTextString(text: string): string {
  let asciiOnly = true;
  for (let i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i);
    if (code < 0x20 || code > 0x7e) {
      asciiOnly = false;
      break;
    }
  }
  if (asciiOnly) return literal(toWinAnsi(text));
  let hex = 'FEFF';
  for (let i = 0; i < text.length; i += 1) {
    hex += text.charCodeAt(i).toString(16).toUpperCase().padStart(4, '0');
  }
  return `<${hex}>`;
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
  const rawNow = options.now ?? new Date();
  const now = Number.isNaN(rawNow.getTime()) ? new Date(0) : rawNow;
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
  const { imageNames, xObjectDict } = registerImageXObjects(chosen, add, (text) => encoder.encode(text));
  const resources = add(`<< /Font << ${fontIds.map((id, index) => `/F${index + 1} ${id} 0 R`).join(' ')} >>${xObjectDict} >>`);

  const pageIds: number[] = [];
  const summary: PdfExport['sheets'] = [];
  const warnings: PdfExport['warnings'] = [];
  for (const sheet of chosen) {
    const layout = computePrintLayout(model, sheet, { fileName, now });
    const mergeIndex = buildMergeIndex(sheet.merges);
    for (const warning of layout.warnings) warnings.push({ sheet: sheet.name, warning });
    summary.push({ name: sheet.name, pages: layout.pageCount, scale: layout.scale });
    for (const page of layout.pages) {
      const content = zlibSync(strToU8(drawPage(model, sheet, layout, page, mergeIndex, imageNames)));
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
    `<< /Producer ${literal(toWinAnsi('CellForge'))} /CreationDate (${pdfDate(now)})${title === undefined ? '' : ` /Title ${pdfTextString(title)}`} >>`,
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
