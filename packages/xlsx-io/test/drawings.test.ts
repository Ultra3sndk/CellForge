/**
 * Pictures and shapes: written into the sheet's drawing part beside charts,
 * lifted back when this application wrote them, left alone when anyone else did.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  addDrawing,
  createChart,
  createEmptyWorkbook,
  createImage,
  createShape,
  moveDrawing,
  removeDrawing,
  setCellValue,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import type { CompatibilityReport } from '../src/report.js';
import { parseDrawingAnchor, serializeDrawingAnchor } from '../src/drawings.js';
import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';
import { worksheetChildren } from '../src/package-parts.js';

/** A valid 1 × 1 PNG. */
const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (character) => character.charCodeAt(0),
);

function sampleWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Region');
  setCellValue(sheet, 'B1', 'Sales');
  setCellValue(sheet, 'A2', 'East');
  setCellValue(sheet, 'B2', 10);
  addDrawing(sheet, createImage(sheet, { data: PNG_1X1, at: 'D2', description: 'Logo "maison" & <cie>' }));
  addDrawing(
    sheet,
    createShape(sheet, { preset: 'roundRect', at: 'D8', fill: '4472C4', line: '2F528F', lineWidth: 19_050, text: 'Ligne 1\n\nLigne 3 & <fin>', name: 'Cadre' }),
  );
  return workbook;
}

function text(archive: Record<string, Uint8Array>, name: string): string {
  const bytes = archive[name];
  if (bytes === undefined) throw new Error(`missing part ${name}`);
  return strFromU8(bytes);
}

function patchPart(bytes: Uint8Array, name: string, edit: (xml: string) => string): Uint8Array {
  const archive = unzipSync(bytes);
  archive[name] = strToU8(edit(strFromU8(archive[name]!)));
  return zipSync(archive);
}

const STAMP = /<a:extLst>[\s\S]*?<\/a:extLst>/g;

describe('anchors', () => {
  it('serialize deterministically and parse back, ids included', () => {
    const workbook = sampleWorkbook();
    for (const drawing of workbook.sheets[0]!.drawings!) {
      const { id: _id, ...content } = drawing;
      const xml = serializeDrawingAnchor(content, 7, drawing.kind === 'image' ? 'cfim1' : undefined);
      const parsed = parseDrawingAnchor(xml)!;
      expect(parsed.shapeId).toBe(7);
      expect(parsed.relId).toBe(drawing.kind === 'image' ? 'cfim1' : undefined);
      const { image: _image, ...expected } = content;
      expect(parsed.drawing).toEqual(expected);
    }
  });

  it('refuses a form we do not write', () => {
    expect(parseDrawingAnchor('<xdr:absoluteAnchor/>')).toBeUndefined();
    const shape = { kind: 'shape', name: 'S', anchor: { kind: 'oneCell', from: { col: 0, row: 0, colOff: 0, rowOff: 0 }, ext: { cx: 1, cy: 1 } }, shape: { preset: 'rect' } } as const;
    const xml = serializeDrawingAnchor(shape, 2);
    expect(parseDrawingAnchor(xml.replace('prst="rect"', 'prst="cloud"'))).toBeUndefined();
  });
});

describe('drawing round trip', () => {
  it('writes the drawing, the media, their relationships and the sheet element', async () => {
    const archive = unzipSync(await writeWorkbook(sampleWorkbook()));
    expect(Object.keys(archive)).toContain('xl/drawings/drawing1.xml');
    expect(Object.keys(archive)).toContain('xl/media/image1.png');
    expect(archive['xl/media/image1.png']).toEqual(PNG_1X1);
    const types = text(archive, '[Content_Types].xml');
    expect(types).toContain('PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"');
    expect(types).toContain('Extension="png" ContentType="image/png"');
    expect(text(archive, 'xl/worksheets/_rels/sheet1.xml.rels')).toMatch(/relationships\/drawing"[^>]*Target="\.\.\/drawings\/drawing1\.xml"/);
    expect(text(archive, 'xl/drawings/_rels/drawing1.xml.rels')).toMatch(/relationships\/image"[^>]*Target="\.\.\/media\/image1\.png"/);
    expect(text(archive, 'xl/drawings/_rels/drawing1.xml.rels')).toContain('Id="cfim1"');
    expect(text(archive, 'xl/worksheets/sheet1.xml')).toMatch(/<drawing r:id="cfdw1"\/>/);
    const drawing = text(archive, 'xl/drawings/drawing1.xml');
    expect(drawing).toContain('<a:blip r:embed="cfim1"/>');
    expect(drawing).toContain('descr="Logo &quot;maison&quot; &amp; &lt;cie&gt;"');
    // Two objects, two distinct shape ids.
    expect([...drawing.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((match) => match[1])).toEqual(['1', '2']);
  });

  it('lifts what this application wrote and writes it again unchanged', async () => {
    const first = await writeWorkbook(sampleWorkbook());
    const { model, report } = await readWorkbook(first);
    const objects = model.sheets[0]?.drawings;
    expect(objects).toHaveLength(2);
    expect(objects?.[0]).toMatchObject({ kind: 'image', name: 'Picture 1', description: 'Logo "maison" & <cie>', image: { format: 'png' } });
    expect(objects?.[0]?.image?.data).toEqual(PNG_1X1);
    expect(objects?.[1]).toMatchObject({
      kind: 'shape',
      name: 'Cadre',
      shape: { preset: 'roundRect', fill: '4472C4', line: '2F528F', lineWidth: 19_050, text: 'Ligne 1\n\nLigne 3 & <fin>' },
    });
    // Nothing of it is carried any more.
    expect([...model.preservedParts.keys()].filter((name) => /drawings|media/.test(name))).toEqual([]);
    expect(model.sheets[0]?.preservedElements.has('drawing')).toBe(false);
    expect(model.sheets[0]?.preservedRelationships).toBeUndefined();
    expect(report.preserved.some((entry) => entry.feature === 'images')).toBe(true);

    const second = unzipSync(await writeWorkbook(model));
    const original = unzipSync(first);
    expect(text(second, 'xl/drawings/drawing1.xml')).toBe(text(original, 'xl/drawings/drawing1.xml'));
    expect(text(second, 'xl/drawings/_rels/drawing1.xml.rels')).toBe(text(original, 'xl/drawings/_rels/drawing1.xml.rels'));
    expect(second['xl/media/image1.png']).toEqual(original['xl/media/image1.png']);
  });

  it('keeps one media part for a picture shown twice, and gives it back as two objects', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    const first = createImage(sheet, { data: PNG_1X1, at: 'A1' });
    addDrawing(sheet, first);
    addDrawing(sheet, createImage(sheet, { data: first.image!.data, at: 'A5' }));
    const written = await writeWorkbook(workbook);
    expect(Object.keys(unzipSync(written)).filter((name) => name.startsWith('xl/media/'))).toEqual(['xl/media/image1.png']);
    const { model } = await readWorkbook(written);
    expect(model.sheets[0]?.drawings?.map((drawing) => drawing.name)).toEqual(['Picture 1', 'Picture 2']);
  });

  it('follows the model through move, removal and an empty sheet', async () => {
    const { model } = await readWorkbook(await writeWorkbook(sampleWorkbook()));
    const sheet = model.sheets[0]!;
    moveDrawing(sheet, sheet.drawings![1]!.id, 'H12');
    removeDrawing(sheet, sheet.drawings![0]!.id);
    const edited = await readWorkbook(await writeWorkbook(model));
    expect(edited.model.sheets[0]?.drawings).toHaveLength(1);
    expect(edited.model.sheets[0]?.drawings?.[0]?.anchor.from).toEqual({ col: 7, row: 11, colOff: 0, rowOff: 0 });

    edited.model.sheets[0]!.drawings = undefined;
    const archive = unzipSync(await writeWorkbook(edited.model));
    expect(Object.keys(archive).filter((name) => /drawings|media/.test(name))).toEqual([]);
    expect(text(archive, 'xl/worksheets/sheet1.xml')).not.toContain('<drawing');
  });

  it('writes jpeg, gif and bmp pictures under their own extensions and content types', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    const gif = Uint8Array.from([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 0x04, 0x00, 0x04, 0x00, 0, 0]);
    const bmp = new Uint8Array(54);
    bmp.set([0x42, 0x4d]);
    new DataView(bmp.buffer).setUint32(14, 40, true);
    new DataView(bmp.buffer).setInt32(18, 4, true);
    new DataView(bmp.buffer).setInt32(22, 4, true);
    const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xc0, 0x00, 0x0b, 0x08, 0x00, 0x04, 0x00, 0x04, 0x01, 0x01, 0x11, 0x00, 0xff, 0xd9]);
    for (const [row, data] of [gif, bmp, jpeg].entries()) addDrawing(sheet, createImage(sheet, { data, at: { col: 0, row } }));
    const written = await writeWorkbook(workbook);
    const archive = unzipSync(written);
    expect(Object.keys(archive).filter((name) => name.startsWith('xl/media/')).sort()).toEqual([
      'xl/media/image1.gif',
      'xl/media/image2.bmp',
      'xl/media/image3.jpeg',
    ]);
    const types = text(archive, '[Content_Types].xml');
    for (const type of ['image/gif', 'image/bmp', 'image/jpeg']) expect(types).toContain(`ContentType="${type}"`);
    const { model } = await readWorkbook(written);
    expect(model.sheets[0]?.drawings?.map((drawing) => drawing.image?.format)).toEqual(['gif', 'bmp', 'jpeg']);
  });
});

describe('drawings beside charts', () => {
  function withChart(): WorkbookModel {
    const workbook = sampleWorkbook();
    const sheet = workbook.sheets[0]!;
    sheet.charts = [createChart(sheet, { type: 'col', dataRange: 'A1:B2' })];
    return workbook;
  }

  it('shares one drawing part, with distinct ids and in schema order', async () => {
    const archive = unzipSync(await writeWorkbook(withChart()));
    expect(Object.keys(archive).filter((name) => /^xl\/drawings\/drawing\d+\.xml$/.test(name))).toEqual(['xl/drawings/drawing1.xml']);
    const drawing = text(archive, 'xl/drawings/drawing1.xml');
    expect(drawing).toContain('<c:chart ');
    expect(drawing).toContain('<xdr:pic>');
    expect(drawing).toContain('<xdr:sp ');
    const ids = [...drawing.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((match) => match[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids).toHaveLength(3);
    expect(text(archive, 'xl/worksheets/sheet1.xml').match(/<drawing\b/g)).toHaveLength(1);
    expect(worksheetChildren(text(archive, 'xl/worksheets/sheet1.xml')).filter((child) => child.name === 'drawing')).toHaveLength(1);
  });

  it('reads chart and objects apart, and writes them again the same', async () => {
    const first = await writeWorkbook(withChart());
    const { model } = await readWorkbook(first);
    expect(model.sheets[0]?.charts).toHaveLength(1);
    expect(model.sheets[0]?.drawings).toHaveLength(2);
    expect([...model.preservedParts.keys()].filter((name) => /drawings\/drawing|media/.test(name))).toEqual([]);
    const second = unzipSync(await writeWorkbook(model));
    const original = unzipSync(first);
    expect(text(second, 'xl/drawings/drawing1.xml')).toBe(text(original, 'xl/drawings/drawing1.xml'));
    expect(text(second, 'xl/drawings/_rels/drawing1.xml.rels')).toBe(text(original, 'xl/drawings/_rels/drawing1.xml.rels'));
  });

  it('survives removing the chart while the objects stay, and the reverse', async () => {
    const { model } = await readWorkbook(await writeWorkbook(withChart()));
    model.sheets[0]!.charts = undefined;
    const objectsOnly = await readWorkbook(await writeWorkbook(model));
    expect(objectsOnly.model.sheets[0]?.charts).toBeUndefined();
    expect(objectsOnly.model.sheets[0]?.drawings).toHaveLength(2);

    objectsOnly.model.sheets[0]!.drawings = undefined;
    objectsOnly.model.sheets[0]!.charts = [createChart(objectsOnly.model.sheets[0]!, { type: 'line', dataRange: 'A1:B2' })];
    const chartOnly = await readWorkbook(await writeWorkbook(objectsOnly.model));
    expect(chartOnly.model.sheets[0]?.charts).toHaveLength(1);
    expect(chartOnly.model.sheets[0]?.drawings).toBeUndefined();
  });
});

describe('drawings written by someone else', () => {
  it('leaves an unstamped picture, its anchor and its media byte for byte alone', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/drawings/drawing1.xml', (xml) => xml.replace(STAMP, ''));
    const original = unzipSync(stripped);
    const { model } = await readWorkbook(stripped);
    expect(model.sheets[0]?.drawings).toBeUndefined();
    expect(strFromU8(model.preservedParts.get('xl/drawings/drawing1.xml')!)).toBe(text(original, 'xl/drawings/drawing1.xml'));
    expect(model.preservedParts.get('xl/media/image1.png')).toEqual(PNG_1X1);

    const rewritten = unzipSync(await writeWorkbook(model));
    expect(text(rewritten, 'xl/drawings/drawing1.xml')).toBe(text(original, 'xl/drawings/drawing1.xml'));
    expect(rewritten['xl/media/image1.png']).toEqual(PNG_1X1);
    expect(text(rewritten, 'xl/worksheets/sheet1.xml')).toContain('<drawing ');
  });

  it('does not lift a stamped anchor that no longer re-serializes identically', async () => {
    const edited = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/drawings/drawing1.xml', (xml) =>
      xml.replace('<a:srgbClr val="4472C4"/>', '<a:srgbClr val="4472C4"><a:lumMod val="75000"/></a:srgbClr>'),
    );
    const { model } = await readWorkbook(edited);
    // The picture is still ours; the dressed-up shape stays carried.
    expect(model.sheets[0]?.drawings?.map((drawing) => drawing.kind)).toEqual(['image']);
    expect(strFromU8(model.preservedParts.get('xl/drawings/drawing1.xml')!)).toContain('lumMod');
    const rewritten = unzipSync(await writeWorkbook(model));
    const drawing = text(rewritten, 'xl/drawings/drawing1.xml');
    expect(drawing).toContain('lumMod');
    expect(drawing).toContain('<xdr:pic>');
    expect(drawing.match(/<xdr:cNvPr id="(\d+)"/g)).toHaveLength(2);
    const ids = [...drawing.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((match) => match[1]);
    expect(new Set(ids).size).toBe(2);
  });

  it('does not lift a picture whose media is not a raster format we recognize', async () => {
    const written = await writeWorkbook(sampleWorkbook());
    const archive = unzipSync(written);
    archive['xl/media/image1.png'] = strToU8('<svg/>');
    const { model } = await readWorkbook(zipSync(archive));
    expect(model.sheets[0]?.drawings?.map((drawing) => drawing.kind)).toEqual(['shape']);
    expect(model.preservedParts.get('xl/media/image1.png')).toEqual(strToU8('<svg/>'));
  });

  it('adds our objects to a carried drawing without touching its foreign anchors', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/drawings/drawing1.xml', (xml) => xml.replace(STAMP, ''));
    const { model } = await readWorkbook(stripped);
    const carried = strFromU8(model.preservedParts.get('xl/drawings/drawing1.xml')!);
    const sheet = model.sheets[0]!;
    addDrawing(sheet, createShape(sheet, { preset: 'ellipse', at: 'H2', name: 'Nouvelle' }));
    const archive = unzipSync(await writeWorkbook(model));
    const drawing = text(archive, 'xl/drawings/drawing1.xml');
    // Every anchor that was there is still there, in the same bytes and order.
    const anchors = [...carried.matchAll(/<xdr:oneCellAnchor>[\s\S]*?<\/xdr:oneCellAnchor>/g)].map((match) => match[0]);
    expect(anchors).toHaveLength(2);
    let cursor = 0;
    for (const anchor of anchors) {
      const at = drawing.indexOf(anchor, cursor);
      expect(at).toBeGreaterThanOrEqual(cursor);
      cursor = at + anchor.length;
    }
    expect(drawing).toContain('name="Nouvelle"');
    const ids = [...drawing.matchAll(/<xdr:cNvPr id="(\d+)"/g)].map((match) => match[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(archive['xl/media/image1.png']).toEqual(PNG_1X1);
  });

  it('reports, and leaves the sheet alone, when the carried drawing cannot be read', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/drawings/drawing1.xml', (xml) => xml.replace(STAMP, ''));
    const { model } = await readWorkbook(stripped);
    model.preservedParts.set('xl/drawings/drawing1.xml', strToU8('<broken/>'));
    const sheet = model.sheets[0]!;
    addDrawing(sheet, createShape(sheet, { preset: 'rect', at: 'H2' }));
    const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
    const archive = unzipSync(await writeWorkbook(model, { report }));
    expect(report.degraded.some((entry) => entry.feature === 'drawings')).toBe(true);
    expect(text(archive, 'xl/drawings/drawing1.xml')).toBe('<broken/>');
  });
});
