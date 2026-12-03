/**
 * Picture and shape helpers that do not depend on OOXML.
 *
 * Creating, finding, moving, resizing and removing the drawing objects of a
 * sheet. Charts are a separate list (`SheetModel.charts`); both end up in the
 * same drawing part when the workbook is written.
 */

import { MAX_COLUMN_INDEX, MAX_ROW_INDEX, parseCellKey } from './address.js';
import type {
  ChartAnchorModel,
  DrawingImageFormat,
  DrawingObjectModel,
  DrawingShapePreset,
  SheetModel,
} from './types.js';

let drawingIdCounter = 0;

/** EMU per pixel at 96 dpi, which is how Excel sizes a picture it inserts. */
export const EMU_PER_PIXEL = 9_525;

/** Longest side a newly inserted picture is scaled down to, in EMU (8 inches). */
export const MAX_INSERTED_IMAGE_SIDE = 7_315_200;

/** Default size of a newly inserted shape, in EMU (2″ × 1″). */
export const DEFAULT_SHAPE_EXTENT = { cx: 1_828_800, cy: 914_400 };

/** Largest picture accepted, in bytes. */
export const MAX_IMAGE_BYTES = 25 * 1024 * 1024;

/** Largest extent accepted on either side, in EMU. */
const MAX_EXTENT = 2_147_483_647;

/** Shape geometries the application can create. */
export const DRAWING_SHAPE_PRESETS: readonly DrawingShapePreset[] = [
  'rect',
  'roundRect',
  'ellipse',
  'triangle',
  'diamond',
  'rightArrow',
  'leftArrow',
  'upArrow',
  'downArrow',
  'star5',
];

/**
 * Allocates a drawing identifier unique for this process.
 *
 * @returns A fresh id.
 */
export function nextDrawingId(): string {
  drawingIdCounter += 1;
  return `drawing-${drawingIdCounter.toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
}

/**
 * Copies a drawing object so later edits cannot reach the original.
 *
 * The picture bytes are shared, not copied: they are never edited in place and
 * a workbook can hold many megabytes of them.
 *
 * @param drawing Object to copy.
 * @returns An independent copy.
 */
export function cloneDrawing(drawing: DrawingObjectModel): DrawingObjectModel {
  return {
    ...drawing,
    anchor: cloneAnchor(drawing.anchor),
    ...(drawing.image === undefined ? {} : { image: { ...drawing.image } }),
    ...(drawing.shape === undefined ? {} : { shape: { ...drawing.shape } }),
  };
}

function cloneAnchor(anchor: ChartAnchorModel): ChartAnchorModel {
  return {
    ...anchor,
    from: { ...anchor.from },
    ...(anchor.to === undefined ? {} : { to: { ...anchor.to } }),
    ...(anchor.ext === undefined ? {} : { ext: { ...anchor.ext } }),
  };
}

/** What can be told about a picture without decoding it. */
export interface ImageInfo {
  format: DrawingImageFormat;
  /** Width in pixels. */
  width: number;
  /** Height in pixels. */
  height: number;
}

/**
 * Recognizes a raster picture by its bytes and reads its size.
 *
 * The file extension is not trusted: Excel opens a picture by what it is, and a
 * mislabelled one would be written under the wrong content type.
 *
 * @param data Picture file content.
 * @returns Format and pixel size, or `undefined` when it is not a PNG, JPEG, GIF or BMP.
 */
export function sniffImage(data: Uint8Array): ImageInfo | undefined {
  const byte = (index: number): number => data[index] ?? 0;
  const be32 = (at: number): number => ((byte(at) << 24) | (byte(at + 1) << 16) | (byte(at + 2) << 8) | byte(at + 3)) >>> 0;
  const le16 = (at: number): number => byte(at) | (byte(at + 1) << 8);
  const le32 = (at: number): number => (byte(at) | (byte(at + 1) << 8) | (byte(at + 2) << 16) | (byte(at + 3) << 24)) | 0;
  const le32u = (at: number): number => le32(at) >>> 0;

  // PNG: signature, followed by a 13-byte IHDR chunk holding width and height.
  if (
    data.length >= 24 &&
    byte(0) === 0x89 &&
    byte(1) === 0x50 &&
    byte(2) === 0x4e &&
    byte(3) === 0x47 &&
    byte(4) === 0x0d &&
    byte(5) === 0x0a &&
    byte(6) === 0x1a &&
    byte(7) === 0x0a
  ) {
    if (
      be32(8) !== 13 ||
      byte(12) !== 0x49 ||
      byte(13) !== 0x48 ||
      byte(14) !== 0x44 ||
      byte(15) !== 0x52
    ) {
      return undefined;
    }
    const width = be32(16);
    const height = be32(20);
    return width > 0 && height > 0 && width <= 0x7fffffff && height <= 0x7fffffff
      ? { format: 'png', width, height }
      : undefined;
  }

  // GIF: logical screen width and height, little endian.
  if (
    data.length >= 10 &&
    byte(0) === 0x47 &&
    byte(1) === 0x49 &&
    byte(2) === 0x46 &&
    byte(3) === 0x38 &&
    (byte(4) === 0x37 || byte(4) === 0x39) &&
    byte(5) === 0x61
  ) {
    const width = le16(6);
    const height = le16(8);
    return width > 0 && height > 0 ? { format: 'gif', width, height } : undefined;
  }

  // BMP: BITMAPCOREHEADER (DIB size 12) or BITMAPINFOHEADER+ (DIB size >= 40).
  if (data.length >= 26 && byte(0) === 0x42 && byte(1) === 0x4d) {
    const dibSize = le32u(14);
    if (dibSize === 12) {
      const width = le16(18);
      const height = le16(20);
      return width > 0 && height > 0 ? { format: 'bmp', width, height } : undefined;
    }
    if (dibSize >= 40 && data.length >= 14 + dibSize) {
      const width = le32(18);
      const rawHeight = le32(22);
      const height = rawHeight === -2147483648 ? 0 : Math.abs(rawHeight);
      return width > 0 && height > 0 ? { format: 'bmp', width, height } : undefined;
    }
    return undefined;
  }

  // JPEG: walk marker segments to the first start-of-frame marker before SOS/EOI.
  if (data.length >= 4 && byte(0) === 0xff && byte(1) === 0xd8) {
    let at = 2;
    while (at + 1 < data.length) {
      if (byte(at) !== 0xff) return undefined;
      while (at + 1 < data.length && byte(at + 1) === 0xff) at += 1;
      if (at + 1 >= data.length) return undefined;
      const marker = byte(at + 1);
      if (marker === 0x00 || marker === 0xd9 || marker === 0xda) return undefined;
      // Standalone markers carry no length.
      if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        at += 2;
        continue;
      }
      if (at + 4 > data.length) return undefined;
      const length = (byte(at + 2) << 8) | byte(at + 3);
      if (length < 2 || at + 2 + length > data.length) return undefined;
      const isFrame = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;
      if (isFrame) {
        if (length < 7 || at + 9 > data.length) return undefined;
        const height = (byte(at + 5) << 8) | byte(at + 6);
        const width = (byte(at + 7) << 8) | byte(at + 8);
        return width > 0 && height > 0 ? { format: 'jpeg', width, height } : undefined;
      }
      at += 2 + length;
    }
  }
  return undefined;
}

/**
 * Normalizes a colour to upper-case RGB hex.
 *
 * @param color Colour with or without a leading `#`.
 * @returns Six hex digits.
 * @throws Error when it is not six hex digits.
 */
function normalizeColor(color: string): string {
  const hex = color.replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) throw new Error(`Invalid colour: ${color}`);
  return hex.toUpperCase();
}

function checkExtent(name: string, value: number): number {
  if (!Number.isFinite(value)) {
    throw new Error(`A drawing ${name} must be a positive number of EMU`);
  }
  const rounded = Math.round(value);
  if (rounded < 1 || rounded > MAX_EXTENT) {
    throw new Error(`A drawing ${name} must be a positive number of EMU`);
  }
  return rounded;
}

function checkOffset(name: string, value: number | undefined): number {
  if (value === undefined) return 0;
  if (!Number.isFinite(value) || value < 0 || value > MAX_EXTENT) {
    throw new Error(`A drawing ${name} must be a non-negative finite number of EMU`);
  }
  return Math.round(value);
}

/**
 * Resolves where an object is placed.
 *
 * @param at Top-left cell, as an A1 key or a zero-based position.
 * @returns The anchor point.
 * @throws Error when the cell is outside the sheet.
 */
function pointAt(at: string | { col: number; row: number }): { col: number; row: number } {
  const cell = typeof at === 'string' ? parseCellKey(at) : at;
  if (
    cell === undefined ||
    !Number.isInteger(cell.col) ||
    !Number.isInteger(cell.row) ||
    cell.col < 0 ||
    cell.row < 0 ||
    cell.col > MAX_COLUMN_INDEX ||
    cell.row > MAX_ROW_INDEX
  ) {
    throw new Error(`Invalid anchor cell: ${typeof at === 'string' ? at : JSON.stringify(at)}`);
  }
  return { col: cell.col, row: cell.row };
}

/**
 * Finds the first free default name (`Picture 1`, `Picture 2`, ...) on a sheet.
 *
 * @param sheet Worksheet that will own the object.
 * @param base Name without number.
 * @returns A name no other object of the sheet uses.
 */
export function uniqueDrawingName(sheet: SheetModel, base: string): string {
  const used = new Set((sheet.drawings ?? []).map((drawing) => drawing.name));
  let index = 1;
  while (used.has(`${base} ${index}`)) index += 1;
  return `${base} ${index}`;
}

/**
 * Builds a picture ready to place on a sheet.
 *
 * Without an explicit size the picture takes its pixel size at 96 dpi, scaled
 * down to fit {@link MAX_INSERTED_IMAGE_SIDE}; with one side given the other
 * follows the picture's proportions.
 *
 * @param sheet Worksheet that will own the picture.
 * @param options Content, top-left cell, optional name, alternative text and size in EMU.
 * @returns The new drawing object.
 * @throws Error when the bytes are not a supported picture or are too large.
 */
export function createImage(
  sheet: SheetModel,
  options: {
    data: Uint8Array;
    at: string | { col: number; row: number };
    name?: string;
    description?: string;
    width?: number;
    height?: number;
  },
): DrawingObjectModel {
  if (options.data.length > MAX_IMAGE_BYTES) throw new Error('The picture is too large');
  const info = sniffImage(options.data);
  if (info === undefined) throw new Error('Unsupported picture: expected PNG, JPEG, GIF or BMP');

  let cx: number;
  let cy: number;
  if (options.width !== undefined && options.height !== undefined) {
    cx = checkExtent('width', options.width);
    cy = checkExtent('height', options.height);
  } else if (options.width !== undefined) {
    cx = checkExtent('width', options.width);
    cy = checkExtent('height', Math.max(1, Math.round((cx * info.height) / info.width)));
  } else if (options.height !== undefined) {
    cy = checkExtent('height', options.height);
    cx = checkExtent('width', Math.max(1, Math.round((cy * info.width) / info.height)));
  } else {
    const natural = { cx: info.width * EMU_PER_PIXEL, cy: info.height * EMU_PER_PIXEL };
    const scale = Math.min(1, MAX_INSERTED_IMAGE_SIDE / Math.max(natural.cx, natural.cy));
    cx = checkExtent('width', Math.max(1, Math.round(natural.cx * scale)));
    cy = checkExtent('height', Math.max(1, Math.round(natural.cy * scale)));
  }

  const point = pointAt(options.at);
  return {
    id: nextDrawingId(),
    kind: 'image',
    name: options.name === undefined || options.name === '' ? uniqueDrawingName(sheet, 'Picture') : options.name,
    ...(options.description === undefined || options.description === '' ? {} : { description: options.description }),
    anchor: { kind: 'oneCell', from: { ...point, colOff: 0, rowOff: 0 }, ext: { cx, cy } },
    image: { format: info.format, data: options.data },
  };
}

/**
 * Builds a shape ready to place on a sheet.
 *
 * @param sheet Worksheet that will own the shape.
 * @param options Geometry, top-left cell, and optional appearance, text and size in EMU.
 * @returns The new drawing object.
 * @throws Error when the geometry, a colour or a size is invalid.
 */
export function createShape(
  sheet: SheetModel,
  options: {
    preset: DrawingShapePreset;
    at: string | { col: number; row: number };
    name?: string;
    description?: string;
    fill?: string;
    line?: string;
    lineWidth?: number;
    text?: string;
    width?: number;
    height?: number;
  },
): DrawingObjectModel {
  if (!DRAWING_SHAPE_PRESETS.includes(options.preset)) throw new Error(`Unsupported shape: ${options.preset}`);
  const cx = checkExtent('width', options.width ?? DEFAULT_SHAPE_EXTENT.cx);
  const cy = checkExtent('height', options.height ?? DEFAULT_SHAPE_EXTENT.cy);
  const point = pointAt(options.at);
  const text = options.text === undefined ? undefined : options.text.replace(/\r\n?/g, '\n');
  return {
    id: nextDrawingId(),
    kind: 'shape',
    name: options.name === undefined || options.name === '' ? uniqueDrawingName(sheet, 'Shape') : options.name,
    ...(options.description === undefined || options.description === '' ? {} : { description: options.description }),
    anchor: { kind: 'oneCell', from: { ...point, colOff: 0, rowOff: 0 }, ext: { cx, cy } },
    shape: {
      preset: options.preset,
      ...(options.fill === undefined ? {} : { fill: normalizeColor(options.fill) }),
      ...(options.line === undefined ? {} : { line: normalizeColor(options.line) }),
      ...(options.lineWidth === undefined ? {} : { lineWidth: checkExtent('line width', options.lineWidth) }),
      ...(text === undefined || text === '' ? {} : { text }),
    },
  };
}

/**
 * Finds an object by id.
 *
 * @param sheet Worksheet to search.
 * @param drawingId Identity of the object.
 * @returns The object, or `undefined`.
 */
export function getDrawing(sheet: SheetModel, drawingId: string): DrawingObjectModel | undefined {
  return sheet.drawings?.find((drawing) => drawing.id === drawingId);
}

/**
 * Lists the objects of a sheet in reading order of their top-left corner.
 *
 * @param sheet Worksheet to read.
 * @returns A sorted copy of the list.
 */
export function listDrawings(sheet: SheetModel): DrawingObjectModel[] {
  return [...(sheet.drawings ?? [])].sort(
    (left, right) => left.anchor.from.row - right.anchor.from.row || left.anchor.from.col - right.anchor.from.col,
  );
}

/**
 * Adds an object to a worksheet.
 *
 * @param sheet Worksheet to edit.
 * @param drawing Object to append.
 * @throws Error when the object is malformed, or its id is already on the sheet.
 */
export function addDrawing(sheet: SheetModel, drawing: DrawingObjectModel): void {
  assertDrawing(drawing);
  if (getDrawing(sheet, drawing.id) !== undefined) throw new Error(`Drawing ${drawing.id} is already on the sheet`);
  if (sheet.drawings === undefined) sheet.drawings = [];
  sheet.drawings.push(drawing);
}

const DRAWING_IMAGE_FORMATS: readonly DrawingImageFormat[] = ['png', 'jpeg', 'gif', 'bmp'];

/**
 * Checks that an object holds what its kind needs.
 *
 * @param drawing Object to check.
 * @throws Error when it does not.
 */
function assertDrawing(drawing: DrawingObjectModel): void {
  if (drawing.kind !== 'image' && drawing.kind !== 'shape') {
    throw new Error(`Unsupported drawing kind: ${String(drawing.kind)}`);
  }
  if (typeof drawing.id !== 'string' || drawing.id === '') {
    throw new Error('A drawing needs a non-empty id');
  }
  if (typeof drawing.name !== 'string' || drawing.name === '') {
    throw new Error('A drawing needs a non-empty name');
  }
  if (drawing.kind === 'image') {
    if (drawing.image === undefined || drawing.shape !== undefined) {
      throw new Error('A picture needs image content and no shape');
    }
    if (!DRAWING_IMAGE_FORMATS.includes(drawing.image.format)) {
      throw new Error(`Unsupported picture format: ${String(drawing.image.format)}`);
    }
    if (
      !(drawing.image.data instanceof Uint8Array) ||
      drawing.image.data.length === 0 ||
      drawing.image.data.length > MAX_IMAGE_BYTES
    ) {
      throw new Error('A picture needs non-empty image data within size limits');
    }
  }
  if (drawing.kind === 'shape') {
    if (drawing.shape === undefined || drawing.image !== undefined) {
      throw new Error('A shape needs a geometry and no image content');
    }
    if (!DRAWING_SHAPE_PRESETS.includes(drawing.shape.preset)) {
      throw new Error(`Unsupported shape: ${String(drawing.shape.preset)}`);
    }
    if (drawing.shape.fill !== undefined) normalizeColor(drawing.shape.fill);
    if (drawing.shape.line !== undefined) normalizeColor(drawing.shape.line);
    if (drawing.shape.lineWidth !== undefined) checkExtent('line width', drawing.shape.lineWidth);
  }
  if (drawing.anchor.kind !== 'oneCell' && drawing.anchor.kind !== 'twoCell') {
    throw new Error(`Unsupported anchor kind: ${String(drawing.anchor.kind)}`);
  }
  pointAt(drawing.anchor.from);
  checkOffset('colOff', drawing.anchor.from.colOff);
  checkOffset('rowOff', drawing.anchor.from.rowOff);
  if (drawing.anchor.kind === 'twoCell') {
    if (drawing.anchor.to === undefined) throw new Error('A two-cell anchor needs a bottom-right corner');
    pointAt(drawing.anchor.to);
    checkOffset('colOff', drawing.anchor.to.colOff);
    checkOffset('rowOff', drawing.anchor.to.rowOff);
  } else if (drawing.anchor.ext === undefined) {
    throw new Error('A one-cell anchor needs an extent');
  } else {
    checkExtent('width', drawing.anchor.ext.cx);
    checkExtent('height', drawing.anchor.ext.cy);
  }
}

/**
 * Replaces an object by id.
 *
 * @param sheet Worksheet to edit.
 * @param drawing Object that replaces the one with the same id.
 * @returns `true` when an object was replaced.
 * @throws Error when the new object is malformed.
 */
export function updateDrawing(sheet: SheetModel, drawing: DrawingObjectModel): boolean {
  if (sheet.drawings === undefined) return false;
  const index = sheet.drawings.findIndex((entry) => entry.id === drawing.id);
  if (index < 0) return false;
  assertDrawing(drawing);
  sheet.drawings[index] = drawing;
  return true;
}

/**
 * Moves an object so its top-left corner lands on a cell.
 *
 * A two-cell anchor keeps its size in cells: the bottom-right corner shifts by
 * the same number of columns and rows.
 *
 * @param sheet Worksheet to edit.
 * @param drawingId Identity of the object.
 * @param to Target top-left cell, as an A1 key or a zero-based position, with optional EMU offsets inside it.
 * @returns `true` when the object moved.
 * @throws Error when the target, or the shifted bottom-right corner, falls outside the sheet.
 */
export function moveDrawing(
  sheet: SheetModel,
  drawingId: string,
  to: string | { col: number; row: number; colOff?: number; rowOff?: number },
): boolean {
  const drawing = getDrawing(sheet, drawingId);
  if (drawing === undefined) return false;
  const target = pointAt(typeof to === 'string' ? to : { col: to.col, row: to.row });
  const colOff = typeof to === 'string' ? 0 : checkOffset('colOff', to.colOff);
  const rowOff = typeof to === 'string' ? 0 : checkOffset('rowOff', to.rowOff);
  const anchor = drawing.anchor;
  const next: ChartAnchorModel = cloneAnchor(anchor);
  next.from = { ...target, colOff, rowOff };
  if (anchor.kind === 'twoCell' && anchor.to !== undefined) {
    const shifted = pointAt({
      col: anchor.to.col + (target.col - anchor.from.col),
      row: anchor.to.row + (target.row - anchor.from.row),
    });
    next.to = { ...shifted, colOff: anchor.to.colOff, rowOff: anchor.to.rowOff };
  }
  drawing.anchor = next;
  return true;
}

/**
 * Gives an object an explicit size.
 *
 * The size is stated in EMU, which a two-cell anchor cannot express without
 * knowing the column widths, so the object becomes a one-cell anchor: it keeps
 * its top-left corner and the size it was given.
 *
 * @param sheet Worksheet to edit.
 * @param drawingId Identity of the object.
 * @param size New width and height in EMU.
 * @returns `true` when the object was resized.
 * @throws Error when a side is not a positive number.
 */
export function resizeDrawing(sheet: SheetModel, drawingId: string, size: { cx: number; cy: number }): boolean {
  const drawing = getDrawing(sheet, drawingId);
  if (drawing === undefined) return false;
  const ext = { cx: checkExtent('width', size.cx), cy: checkExtent('height', size.cy) };
  drawing.anchor = { kind: 'oneCell', from: { ...drawing.anchor.from }, ext };
  return true;
}

/**
 * Edits the name, alternative text, or shape appearance of an object.
 *
 * @param sheet Worksheet to edit.
 * @param drawingId Identity of the object.
 * @param changes Fields to change; `undefined` leaves a field alone, an empty string clears text fields.
 * @returns `true` when the object exists.
 * @throws Error when a colour is invalid or the change targets a picture's shape fields.
 */
export function restyleDrawing(
  sheet: SheetModel,
  drawingId: string,
  changes: {
    name?: string;
    description?: string;
    fill?: string | null;
    line?: string | null;
    lineWidth?: number;
    text?: string;
  },
): boolean {
  const drawing = getDrawing(sheet, drawingId);
  if (drawing === undefined) return false;

  // Validate all requested edits before mutating the drawing.
  const shapeChanged =
    changes.fill !== undefined || changes.line !== undefined || changes.lineWidth !== undefined || changes.text !== undefined;
  let nextFill: string | null | undefined;
  let nextLine: string | null | undefined;
  let nextLineWidth: number | undefined;
  let nextText: string | undefined;
  if (shapeChanged) {
    if (drawing.shape === undefined) throw new Error('Only a shape has a fill, an outline or text');
    if (changes.fill !== undefined) {
      nextFill = changes.fill === null ? null : normalizeColor(changes.fill);
    }
    if (changes.line !== undefined) {
      nextLine = changes.line === null ? null : normalizeColor(changes.line);
    }
    if (changes.lineWidth !== undefined) {
      nextLineWidth = checkExtent('line width', changes.lineWidth);
    }
    if (changes.text !== undefined) {
      nextText = changes.text.replace(/\r\n?/g, '\n');
    }
  }

  if (changes.name !== undefined && changes.name !== '') drawing.name = changes.name;
  if (changes.description !== undefined) {
    if (changes.description === '') delete drawing.description;
    else drawing.description = changes.description;
  }
  if (shapeChanged && drawing.shape !== undefined) {
    const shape = drawing.shape;
    if (nextFill === null) delete shape.fill;
    else if (nextFill !== undefined) shape.fill = nextFill;
    if (nextLine === null) delete shape.line;
    else if (nextLine !== undefined) shape.line = nextLine;
    if (nextLineWidth !== undefined) shape.lineWidth = nextLineWidth;
    if (nextText !== undefined) {
      if (nextText === '') delete shape.text;
      else shape.text = nextText;
    }
  }
  return true;
}

/**
 * Removes an object by id.
 *
 * @param sheet Worksheet to edit.
 * @param drawingId Identity of the object.
 * @returns `true` when an object was removed.
 */
export function removeDrawing(sheet: SheetModel, drawingId: string): boolean {
  if (sheet.drawings === undefined) return false;
  const next = sheet.drawings.filter((entry) => entry.id !== drawingId);
  if (next.length === sheet.drawings.length) return false;
  sheet.drawings = next.length === 0 ? undefined : next;
  return true;
}
