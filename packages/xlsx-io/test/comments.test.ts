/**
 * Comments (notes): written as a comments part plus a VML drawing, lifted back
 * when this application wrote them, left alone when anyone else did.
 */

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  createChart,
  createEmptyWorkbook,
  insertTable,
  setCellValue,
  setComment,
  type WorkbookModel,
} from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import type { CompatibilityReport } from '../src/report.js';
import { readWorkbook } from '../src/read.js';
import { writeWorkbook } from '../src/write.js';
import { worksheetChildren } from '../src/package-parts.js';
import { parseCommentsPart, parseVml, serializeCommentsPart, serializeVml } from '../src/comments.js';

function sampleWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Data' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'Region');
  setCellValue(sheet, 'B2', 10);
  setComment(sheet, 'B2', 'Vérifier ce chiffre', { author: 'Claire' });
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

describe('note parts', () => {
  it('serialize deterministically and parse back to the same parts', () => {
    const notes = [
      { ref: 'B2', author: 'Claire', text: 'a & <b>\nsuite' },
      { ref: 'D5', text: 'anonyme', visible: true, width: 200, height: 100 },
      { ref: 'A1', author: 'Claire', text: '' },
    ];
    const comments = serializeCommentsPart(notes);
    const drawing = serializeVml(notes, 3);
    expect(comments).toContain('<authors><author>Claire</author><author></author></authors>');
    expect(comments).toContain('authorId="1"');
    expect(drawing).toContain('<o:idmap v:ext="edit" data="3"/>');
    expect(drawing).toContain('id="_x0000_s3073"');
    expect(drawing).toContain('<x:Visible/>');
    expect(parseCommentsPart(comments)).toEqual(notes.map(({ visible: _v, width: _w, height: _h, ...rest }) => rest));
    const shapes = parseVml(drawing)!;
    expect(shapes.idmap).toBe(3);
    expect(shapes.shapes.map((shape) => shape.ref)).toEqual(['B2', 'D5', 'A1']);
    expect(shapes.shapes[1]).toMatchObject({ visible: true, width: 200, height: 100 });
    expect(shapes.shapes[0]).toMatchObject({ visible: false, width: undefined, height: undefined });
  });

  it('refuse a drawing that holds anything but notes', () => {
    const drawing = serializeVml([{ ref: 'A1', text: 'x' }], 1).replace('ObjectType="Note"', 'ObjectType="Button"');
    expect(parseVml(drawing)).toBeUndefined();
  });
});

describe('note round trip', () => {
  it('writes the comments part, the drawing, their relationships and the sheet element', async () => {
    const archive = unzipSync(await writeWorkbook(sampleWorkbook()));
    expect(Object.keys(archive)).toContain('xl/comments1.xml');
    expect(Object.keys(archive)).toContain('xl/drawings/vmlDrawing1.vml');
    const types = text(archive, '[Content_Types].xml');
    expect(types).toContain('PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"');
    expect(types).toContain('Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"');
    const rels = text(archive, 'xl/worksheets/_rels/sheet1.xml.rels');
    expect(rels).toMatch(/relationships\/comments"[^>]*Target="\.\.\/comments1\.xml"/);
    expect(rels).toMatch(/relationships\/vmlDrawing"[^>]*Target="\.\.\/drawings\/vmlDrawing1\.vml"/);
    expect(text(archive, 'xl/worksheets/sheet1.xml')).toMatch(/<legacyDrawing r:id="cfvm1"\/>/);
    expect(text(archive, 'xl/comments1.xml')).toContain('Vérifier ce chiffre');
  });

  it('lifts a note this application wrote and writes it again unchanged', async () => {
    const first = await writeWorkbook(sampleWorkbook());
    const { model, report } = await readWorkbook(first);
    expect(model.sheets[0]?.comments).toMatchObject([{ ref: 'B2', author: 'Claire', text: 'Vérifier ce chiffre' }]);
    expect([...model.preservedParts.keys()].filter((name) => /comments|vmlDrawing/.test(name))).toEqual([]);
    expect(model.sheets[0]?.preservedElements.has('legacyDrawing')).toBe(false);
    expect(report.preserved.some((entry) => entry.feature === 'comments')).toBe(true);

    const second = unzipSync(await writeWorkbook(model));
    const original = unzipSync(first);
    expect(text(second, 'xl/comments1.xml')).toBe(text(original, 'xl/comments1.xml'));
    expect(text(second, 'xl/drawings/vmlDrawing1.vml')).toBe(text(original, 'xl/drawings/vmlDrawing1.vml'));
  });

  it('keeps text, authors, visibility and size through a round trip', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setComment(sheet, 'A1', 'ligne 1\nligne 2 & <fin>', { author: 'Ana', visible: true, width: 220, height: 90 });
    setComment(sheet, 'C4', '  espaces  ');
    setComment(sheet, 'B3', 'autre', { author: 'Ben' });
    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets[0]?.comments?.map(({ id: _id, ...rest }) => rest)).toEqual([
      { ref: 'A1', author: 'Ana', text: 'ligne 1\nligne 2 & <fin>', visible: true, width: 220, height: 90 },
      { ref: 'C4', text: '  espaces  ' },
      { ref: 'B3', author: 'Ben', text: 'autre' },
    ]);
  });

  it('survives edit and removal: the parts follow the model', async () => {
    const { model } = await readWorkbook(await writeWorkbook(sampleWorkbook()));
    const sheet = model.sheets[0]!;
    setComment(sheet, 'B2', 'corrigé');
    const edited = await readWorkbook(await writeWorkbook(model));
    expect(edited.model.sheets[0]?.comments?.[0]?.text).toBe('corrigé');

    edited.model.sheets[0]!.comments = undefined;
    const archive = unzipSync(await writeWorkbook(edited.model));
    expect(Object.keys(archive).filter((name) => /comments|vmlDrawing/.test(name))).toEqual([]);
    expect(text(archive, 'xl/worksheets/sheet1.xml')).not.toContain('legacyDrawing');
  });
});

describe('notes written by someone else', () => {
  it('leaves a comments part without the stamp byte for byte alone', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/comments1.xml', (xml) =>
      xml.replace(/<extLst>[\s\S]*<\/extLst>/, ''),
    );
    const original = text(unzipSync(stripped), 'xl/comments1.xml');
    const { model } = await readWorkbook(stripped);
    expect(model.sheets[0]?.comments).toBeUndefined();
    expect(strFromU8(model.preservedParts.get('xl/comments1.xml')!)).toBe(original);
    expect(model.sheets[0]?.preservedElements.get('legacyDrawing')?.[0]).toContain('<legacyDrawing');

    const rewritten = unzipSync(await writeWorkbook(model));
    const name = Object.keys(rewritten).find((entry) => /^xl\/comments\d+\.xml$/.test(entry))!;
    expect(text(rewritten, name)).toBe(original);
    expect(text(rewritten, 'xl/worksheets/sheet1.xml')).toContain('<legacyDrawing');
  });

  it('does not lift notes whose drawing also holds something else', async () => {
    const withControl = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/drawings/vmlDrawing1.vml', (xml) =>
      xml.replace('</xml>', '<v:shape id="_x0000_s2000"><x:ClientData ObjectType="Button"/></v:shape></xml>'),
    );
    const { model } = await readWorkbook(withControl);
    expect(model.sheets[0]?.comments).toBeUndefined();
    expect(strFromU8(model.preservedParts.get('xl/drawings/vmlDrawing1.vml')!)).toContain('Button');
  });

  it('merges a new note into the carried comments part instead of adding a second part', async () => {
    const stripped = patchPart(await writeWorkbook(sampleWorkbook()), 'xl/comments1.xml', (xml) =>
      xml.replace(/<extLst>[\s\S]*<\/extLst>/, ''),
    );
    const { model } = await readWorkbook(stripped);
    const sheet = model.sheets[0]!;
    setComment(sheet, 'D4', 'nouvelle', { author: 'Dan' });
    setComment(sheet, 'B2', 'remplace la note de Claire', { author: 'Claire' });

    const archive = unzipSync(await writeWorkbook(model));
    const commentParts = Object.keys(archive).filter((name) => /^xl\/comments\d+\.xml$/.test(name));
    const drawings = Object.keys(archive).filter((name) => /\.vml$/.test(name));
    expect(commentParts).toHaveLength(1);
    expect(drawings).toHaveLength(1);
    const notes = parseCommentsPart(text(archive, commentParts[0]!))!;
    expect(notes.map((note) => `${note.ref}:${note.text}`).sort()).toEqual(['B2:remplace la note de Claire', 'D4:nouvelle']);
    const shapes = parseVml(text(archive, drawings[0]!))!;
    expect(shapes.shapes.map((shape) => shape.ref).sort()).toEqual(['B2', 'D4']);
    const ids = [...text(archive, drawings[0]!).matchAll(/<v:shape id="(_x0000_s\d+)"/g)].map((match) => match[1]);
    expect(new Set(ids).size).toBe(ids.length);
    expect(text(archive, 'xl/worksheets/sheet1.xml').match(/<legacyDrawing\b/g)).toHaveLength(1);
  });

  it('reports, and keeps the carried part, when it cannot take new notes', async () => {
    const stripped = patchPart(
      patchPart(await writeWorkbook(sampleWorkbook()), 'xl/comments1.xml', (xml) =>
        xml.replace(/<extLst>[\s\S]*<\/extLst>/, ''),
      ),
      'xl/comments1.xml',
      (xml) => xml.replace(/<authors>[\s\S]*<\/authors>/, ''),
    );
    const { model } = await readWorkbook(stripped);
    setComment(model.sheets[0]!, 'D4', 'nouvelle');
    const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
    const archive = unzipSync(await writeWorkbook(model, { report }));
    expect(report.degraded.some((entry) => entry.feature === 'comments')).toBe(true);
    expect(text(archive, 'xl/comments1.xml')).not.toContain('nouvelle');
  });
});

describe('sheet element order', () => {
  it('orders drawing, legacyDrawing and tableParts as the schema does', async () => {
    const workbook = sampleWorkbook();
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'D1', 'N');
    setCellValue(sheet, 'D2', 1);
    insertTable(workbook, sheet, { range: 'D1:D2', name: 'T' });
    sheet.charts = [createChart(sheet, { type: 'col', dataRange: 'D1:D2' })];
    const archive = unzipSync(await writeWorkbook(workbook));
    const names = worksheetChildren(text(archive, 'xl/worksheets/sheet1.xml')).map((child) => child.name);
    expect(names.slice(-3)).toEqual(['drawing', 'legacyDrawing', 'tableParts']);

    const { model } = await readWorkbook(await writeWorkbook(workbook));
    expect(model.sheets[0]?.charts).toHaveLength(1);
    expect(model.sheets[0]?.tables).toHaveLength(1);
    expect(model.sheets[0]?.comments).toHaveLength(1);
  });
});
