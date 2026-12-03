/**
 * Drawing helpers: sniff, create, find, move, resize, restyle, remove.
 */

import { describe, expect, it } from 'vitest';

import {
  EMU_PER_PIXEL,
  MAX_INSERTED_IMAGE_SIDE,
  addDrawing,
  cloneDrawing,
  cloneWorkbook,
  createEmptyWorkbook,
  createImage,
  createShape,
  getDrawing,
  listDrawings,
  moveDrawing,
  removeDrawing,
  resizeDrawing,
  restyleDrawing,
  sniffImage,
  updateDrawing,
} from '../src/index.js';

/** A valid 1 × 1 PNG. */
const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (character) => character.charCodeAt(0),
);

/** Header-only PNG of a given pixel size: enough for sizing, not decodable. */
function pngHeader(width: number, height: number): Uint8Array {
  const data = new Uint8Array(33);
  data.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52]);
  new DataView(data.buffer).setUint32(16, width);
  new DataView(data.buffer).setUint32(20, height);
  return data;
}

function sheetOf() {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  return { workbook, sheet: workbook.sheets[0]! };
}

describe('sniffImage', () => {
  it('recognizes a PNG and reads its size', () => {
    expect(sniffImage(PNG_1X1)).toEqual({ format: 'png', width: 1, height: 1 });
    expect(sniffImage(pngHeader(640, 480))).toEqual({ format: 'png', width: 640, height: 480 });
  });

  it('recognizes a GIF', () => {
    const gif = Uint8Array.from([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x40, 0x01, 0xf0, 0x00, 0, 0]);
    expect(sniffImage(gif)).toEqual({ format: 'gif', width: 320, height: 240 });
  });

  it('recognizes a BMP (BITMAPINFOHEADER with negative height and BITMAPCOREHEADER)', () => {
    const bmp = new Uint8Array(54);
    bmp.set([0x42, 0x4d]);
    const view = new DataView(bmp.buffer);
    view.setUint32(14, 40, true);
    view.setInt32(18, 100, true);
    view.setInt32(22, -50, true);
    expect(sniffImage(bmp)).toEqual({ format: 'bmp', width: 100, height: 50 });

    // OS/2 BITMAPCOREHEADER (DIB size 12).
    const core = new Uint8Array(26);
    core.set([0x42, 0x4d]);
    const coreView = new DataView(core.buffer);
    coreView.setUint32(14, 12, true);
    coreView.setUint16(18, 32, true);
    coreView.setUint16(20, 16, true);
    expect(sniffImage(core)).toEqual({ format: 'bmp', width: 32, height: 16 });

    // Invalid DIB header size or truncated BITMAPINFOHEADER is rejected.
    const badBmp = new Uint8Array(30);
    badBmp.set([0x42, 0x4d]);
    new DataView(badBmp.buffer).setUint32(14, 40, true);
    expect(sniffImage(badBmp)).toBeUndefined();
  });

  it('recognizes a JPEG by walking to its frame header and rejects malformed/truncated streams', () => {
    const jpeg = Uint8Array.from([
      0xff, 0xd8, // SOI
      0xff, 0xe0, 0x00, 0x04, 0x4a, 0x46, // APP0 with a 2-byte body
      0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x20, 0x00, 0x40, 0x01, 0x01, 0x11, 0x00, // SOF0: 64 × 32
    ]);
    expect(sniffImage(jpeg)).toEqual({ format: 'jpeg', width: 64, height: 32 });

    // EOI or SOS before SOF must stop scanning and return undefined.
    const sosBeforeSof = Uint8Array.from([
      0xff, 0xd8,
      0xff, 0xda, 0x00, 0x02,
      0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x20, 0x00, 0x40, 0x01, 0x01, 0x11, 0x00,
    ]);
    expect(sniffImage(sosBeforeSof)).toBeUndefined();

    const eoiBeforeSof = Uint8Array.from([
      0xff, 0xd8,
      0xff, 0xd9,
      0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x20, 0x00, 0x40, 0x01, 0x01, 0x11, 0x00,
    ]);
    expect(sniffImage(eoiBeforeSof)).toBeUndefined();

    // SOF with length < 7 or truncated payload is rejected.
    const shortSof = Uint8Array.from([0xff, 0xd8, 0xff, 0xc0, 0x00, 0x05, 0x08, 0x00, 0x20]);
    expect(sniffImage(shortSof)).toBeUndefined();
    expect(sniffImage(jpeg.slice(0, jpeg.length - 1))).toBeUndefined();
  });

  it('refuses anything else, non-IHDR PNGs, and truncated files', () => {
    expect(sniffImage(new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>'))).toBeUndefined();
    expect(sniffImage(PNG_1X1.slice(0, 20))).toBeUndefined();
    expect(sniffImage(new Uint8Array())).toBeUndefined();
    expect(sniffImage(pngHeader(0, 5))).toBeUndefined();
    const badChunk = pngHeader(10, 10);
    badChunk[12] = 0x58; // XHDR instead of IHDR
    expect(sniffImage(badChunk)).toBeUndefined();
  });
});

describe('createImage', () => {
  it('sizes the picture at 96 dpi and names it', () => {
    const { sheet } = sheetOf();
    const image = createImage(sheet, { data: pngHeader(200, 100), at: 'C3', description: 'Logo' });
    expect(image).toMatchObject({
      kind: 'image',
      name: 'Picture 1',
      description: 'Logo',
      image: { format: 'png' },
      anchor: { kind: 'oneCell', from: { col: 2, row: 2, colOff: 0, rowOff: 0 }, ext: { cx: 200 * EMU_PER_PIXEL, cy: 100 * EMU_PER_PIXEL } },
    });
  });

  it('scales a large picture down to fit, keeping its proportions', () => {
    const { sheet } = sheetOf();
    const image = createImage(sheet, { data: pngHeader(4000, 1000), at: { col: 0, row: 0 } });
    expect(image.anchor.ext!.cx).toBe(MAX_INSERTED_IMAGE_SIDE);
    expect(image.anchor.ext!.cy).toBe(Math.round(MAX_INSERTED_IMAGE_SIDE / 4));
  });

  it('derives the other side from one given side, rounding before bounds checking', () => {
    const { sheet } = sheetOf();
    const image = createImage(sheet, { data: pngHeader(200, 100), at: 'A1', width: 1_000_000 });
    expect(image.anchor.ext).toEqual({ cx: 1_000_000, cy: 500_000 });
    const thin = createImage(sheet, { data: pngHeader(200, 100), at: 'A1', width: 1 });
    expect(thin.anchor.ext).toEqual({ cx: 1, cy: 1 });
  });

  it('refuses unsupported content, a bad cell and a bad size', () => {
    const { sheet } = sheetOf();
    expect(() => createImage(sheet, { data: new Uint8Array([1, 2, 3]), at: 'A1' })).toThrow(/Unsupported picture/);
    expect(() => createImage(sheet, { data: PNG_1X1, at: 'nope' })).toThrow(/Invalid anchor/);
    expect(() => createImage(sheet, { data: PNG_1X1, at: { col: 20_000, row: 0 } })).toThrow(/Invalid anchor/);
    expect(() => createImage(sheet, { data: PNG_1X1, at: 'A1', width: 0 })).toThrow(/positive/);
  });

  it('picks the first free default name', () => {
    const { sheet } = sheetOf();
    addDrawing(sheet, createImage(sheet, { data: PNG_1X1, at: 'A1' }));
    addDrawing(sheet, createImage(sheet, { data: PNG_1X1, at: 'A2' }));
    expect(sheet.drawings?.map((drawing) => drawing.name)).toEqual(['Picture 1', 'Picture 2']);
    removeDrawing(sheet, sheet.drawings![0]!.id);
    expect(createImage(sheet, { data: PNG_1X1, at: 'A3' }).name).toBe('Picture 1');
  });
});

describe('createShape', () => {
  it('normalizes colours and line breaks, and drops empty options', () => {
    const { sheet } = sheetOf();
    const shape = createShape(sheet, { preset: 'roundRect', at: 'B2', fill: '#4472c4', line: '2f528f', text: 'a\r\nb' });
    expect(shape).toMatchObject({
      kind: 'shape',
      name: 'Shape 1',
      shape: { preset: 'roundRect', fill: '4472C4', line: '2F528F', text: 'a\nb' },
      anchor: { kind: 'oneCell', ext: { cx: 1_828_800, cy: 914_400 } },
    });
    expect(createShape(sheet, { preset: 'rect', at: 'A1', text: '' }).shape).toEqual({ preset: 'rect' });
  });

  it('refuses an unknown geometry and a bad colour', () => {
    const { sheet } = sheetOf();
    expect(() => createShape(sheet, { preset: 'cloud' as never, at: 'A1' })).toThrow(/Unsupported shape/);
    expect(() => createShape(sheet, { preset: 'rect', at: 'A1', fill: 'red' })).toThrow(/Invalid colour/);
  });
});

describe('editing', () => {
  it('adds, finds, lists in reading order and removes', () => {
    const { sheet } = sheetOf();
    const late = createShape(sheet, { preset: 'rect', at: 'D9' });
    const early = createShape(sheet, { preset: 'ellipse', at: 'B1' });
    addDrawing(sheet, late);
    addDrawing(sheet, early);
    expect(getDrawing(sheet, early.id)).toBe(early);
    expect(listDrawings(sheet).map((drawing) => drawing.id)).toEqual([early.id, late.id]);
    expect(() => addDrawing(sheet, late)).toThrow(/already/);
    expect(removeDrawing(sheet, late.id)).toBe(true);
    expect(removeDrawing(sheet, late.id)).toBe(false);
    expect(removeDrawing(sheet, early.id)).toBe(true);
    expect(sheet.drawings).toBeUndefined();
  });

  it('refuses an object that does not hold what its kind needs', () => {
    const { sheet } = sheetOf();
    const shape = createShape(sheet, { preset: 'rect', at: 'A1' });
    expect(() => addDrawing(sheet, { ...shape, kind: 'image' })).toThrow(/picture needs/);
    expect(() => addDrawing(sheet, { ...shape, anchor: { kind: 'twoCell', from: shape.anchor.from } })).toThrow(/two-cell/);
    expect(() => addDrawing(sheet, { ...shape, name: '' })).toThrow(/non-empty name/);
    expect(() => addDrawing(sheet, { ...shape, shape: { preset: 'cloud' as never } })).toThrow(/Unsupported shape/);
    expect(() => addDrawing(sheet, { ...shape, shape: { preset: 'rect', fill: 'nope' } })).toThrow(/Invalid colour/);
    expect(() =>
      addDrawing(sheet, { ...shape, anchor: { ...shape.anchor, from: { col: 0, row: 0, colOff: Number.NaN, rowOff: 0 } } }),
    ).toThrow(/finite/);
  });

  it('moves a one-cell object and rejects invalid offsets', () => {
    const { sheet } = sheetOf();
    const shape = createShape(sheet, { preset: 'rect', at: 'A1' });
    addDrawing(sheet, shape);
    expect(moveDrawing(sheet, shape.id, { col: 3, row: 5, colOff: 100, rowOff: 50 })).toBe(true);
    expect(shape.anchor.from).toEqual({ col: 3, row: 5, colOff: 100, rowOff: 50 });
    expect(shape.anchor.ext).toEqual({ cx: 1_828_800, cy: 914_400 });
    expect(() => moveDrawing(sheet, shape.id, { col: 3, row: 5, colOff: Number.NaN })).toThrow(/finite/);
    expect(() => moveDrawing(sheet, shape.id, { col: 3, row: 5, rowOff: Number.POSITIVE_INFINITY })).toThrow(/finite/);
    expect(() => moveDrawing(sheet, shape.id, { col: 3, row: 5, colOff: -1 })).toThrow(/non-negative/);
    expect(moveDrawing(sheet, 'absent', 'A1')).toBe(false);
  });

  it('moves a two-cell object by shifting both corners', () => {
    const { sheet } = sheetOf();
    const shape = createShape(sheet, { preset: 'rect', at: 'B2' });
    shape.anchor = {
      kind: 'twoCell',
      from: { col: 1, row: 1, colOff: 10, rowOff: 20 },
      to: { col: 4, row: 6, colOff: 30, rowOff: 40 },
    };
    addDrawing(sheet, shape);
    moveDrawing(sheet, shape.id, 'D5');
    expect(shape.anchor).toEqual({
      kind: 'twoCell',
      from: { col: 3, row: 4, colOff: 0, rowOff: 0 },
      to: { col: 6, row: 9, colOff: 30, rowOff: 40 },
    });
    expect(() => moveDrawing(sheet, shape.id, { col: 16_383, row: 0 })).toThrow(/Invalid anchor/);
  });

  it('resizes, turning a two-cell anchor into a one-cell one', () => {
    const { sheet } = sheetOf();
    const shape = createShape(sheet, { preset: 'rect', at: 'B2' });
    shape.anchor = { kind: 'twoCell', from: { col: 1, row: 1, colOff: 0, rowOff: 0 }, to: { col: 4, row: 4, colOff: 0, rowOff: 0 } };
    addDrawing(sheet, shape);
    expect(resizeDrawing(sheet, shape.id, { cx: 123_456, cy: 65_432.4 })).toBe(true);
    expect(shape.anchor).toEqual({ kind: 'oneCell', from: { col: 1, row: 1, colOff: 0, rowOff: 0 }, ext: { cx: 123_456, cy: 65_432 } });
    expect(() => resizeDrawing(sheet, shape.id, { cx: -1, cy: 5 })).toThrow(/positive/);
  });

  it('restyles a shape and renames a picture, but refuses shape fields on a picture', () => {
    const { sheet } = sheetOf();
    const shape = createShape(sheet, { preset: 'rect', at: 'A1', fill: 'FF0000', text: 'x' });
    const picture = createImage(sheet, { data: PNG_1X1, at: 'C1' });
    addDrawing(sheet, shape);
    addDrawing(sheet, picture);
    restyleDrawing(sheet, shape.id, { fill: null, line: '#00ff00', lineWidth: 19_050, text: '', name: 'Cadre', description: 'Un cadre' });
    expect(shape).toMatchObject({ name: 'Cadre', description: 'Un cadre', shape: { preset: 'rect', line: '00FF00', lineWidth: 19_050 } });
    expect(shape.shape).not.toHaveProperty('fill');
    expect(shape.shape).not.toHaveProperty('text');
    restyleDrawing(sheet, picture.id, { description: '' });
    expect(picture).not.toHaveProperty('description');
    expect(() => restyleDrawing(sheet, picture.id, { name: 'ShouldNotApply', fill: 'FF0000' })).toThrow(/Only a shape/);
    expect(picture.name).toBe('Picture 1');
    expect(() => restyleDrawing(sheet, shape.id, { name: 'HalfApplied', fill: '112233', line: 'bad-colour' })).toThrow(/Invalid colour/);
    expect(shape.name).toBe('Cadre');
    expect(shape.shape?.fill).toBeUndefined();
    expect(restyleDrawing(sheet, 'absent', {})).toBe(false);
  });

  it('replaces an object by id', () => {
    const { sheet } = sheetOf();
    const shape = createShape(sheet, { preset: 'rect', at: 'A1' });
    addDrawing(sheet, shape);
    expect(updateDrawing(sheet, { ...shape, name: 'Renommée' })).toBe(true);
    expect(sheet.drawings?.[0]?.name).toBe('Renommée');
    expect(updateDrawing(sheet, { ...shape, id: 'absent' })).toBe(false);
  });
});

describe('copies', () => {
  it('cloneDrawing is independent for anchors and shapes, and shares picture bytes', () => {
    const { sheet } = sheetOf();
    const picture = createImage(sheet, { data: PNG_1X1, at: 'A1' });
    const copy = cloneDrawing(picture);
    copy.anchor.from.col = 9;
    expect(picture.anchor.from.col).toBe(0);
    expect(copy.image?.data).toBe(picture.image?.data);

    const shape = createShape(sheet, { preset: 'rect', at: 'A1', text: 'x' });
    const shapeCopy = cloneDrawing(shape);
    shapeCopy.shape!.text = 'y';
    expect(shape.shape?.text).toBe('x');
  });

  it('cloneWorkbook copies drawings', () => {
    const { workbook, sheet } = sheetOf();
    addDrawing(sheet, createShape(sheet, { preset: 'star5', at: 'E5' }));
    const copy = cloneWorkbook(workbook);
    expect(copy.sheets[0]?.drawings).toEqual(sheet.drawings);
    expect(copy.sheets[0]?.drawings?.[0]).not.toBe(sheet.drawings?.[0]);
  });
});
