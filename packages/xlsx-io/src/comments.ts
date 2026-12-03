/**
 * Comments (notes): lifted from a package into the model, written back as the
 * three things a legacy note needs — a `commentsN.xml` part, a VML drawing that
 * holds the note boxes, and the `<legacyDrawing>` that names the drawing.
 *
 * Fidelity rule: only notes this application wrote are lifted. The comments
 * part must carry the CellForge stamp, and both it and its VML drawing must
 * re-serialize byte for byte from what was parsed out of them; so a drawing that
 * also holds form controls, a note Excel formatted with rich text, or a threaded
 * comment stays in the carried parts, untouched. When a sheet carries comments of
 * someone else's *and* has notes of ours to write, ours are merged into the
 * carried part instead of adding a second one — a sheet can have only one.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';
import {
  DEFAULT_COMMENT_SIZE,
  nextCommentId,
  parseCellKey,
  toCellKey,
  type CommentModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  addRelationship,
  ensureContentType,
  ensureDefaultContentType,
  ensureRootNamespace,
  escapeBody,
  freeRelationshipId,
  hasStamp,
  insertWorksheetChild,
  mainStamp,
  nextIndex,
  NS_MAIN,
  NS_R,
  readRelationships,
  relationshipsPartOf,
  relativeTarget,
  removeWorksheetChildren,
  sheetPartPaths,
  stripContentType,
} from './package-parts.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import { attributeOf, childElements, decodeText, findElement } from './xml-text.js';

const REL_COMMENTS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
const REL_VML = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing';
const CT_COMMENTS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml';
const CT_VML = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
const COMMENTS_PART = /^xl\/comments(\d+)\.xml$/;
const VML_PART = /^xl\/drawings\/vmlDrawing(\d+)\.vml$/;

/** A note as the parts state it, without its model identity. */
type NoteData = Omit<CommentModel, 'id'>;

/**
 * Reports whether the workbook holds at least one modelled comment.
 *
 * @param model Workbook to inspect.
 * @returns `true` when a sheet carries comments.
 */
export function workbookHasComments(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.comments?.length ?? 0) > 0);
}

/**
 * Serializes the comments part.
 *
 * Deterministic on purpose: the reader lifts a part only when this function
 * reproduces it exactly.
 *
 * @param notes Notes, in the order they are written.
 * @returns The part's XML.
 */
export function serializeCommentsPart(notes: readonly NoteData[]): string {
  const authors = [...new Set(notes.map((note) => note.author ?? ''))];
  const list = notes
    .map(
      (note) =>
        `<comment ref="${note.ref}" authorId="${authors.indexOf(note.author ?? '')}" shapeId="0">` +
        `<text><t xml:space="preserve">${escapeBody(note.text)}</t></text></comment>`,
    )
    .join('');
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<comments xmlns="${NS_MAIN}"><authors>${authors.map((author) => `<author>${escapeBody(author)}</author>`).join('')}</authors>` +
    `<commentList>${list}</commentList>${mainStamp()}</comments>`
  );
}

const NOTE_SHAPETYPE =
  `<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">` +
  `<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>`;

/**
 * Reads the comments part of notes this application wrote.
 *
 * @param xml Part content.
 * @returns The notes in file order, or `undefined` when the part is not understood.
 */
export function parseCommentsPart(xml: string): NoteData[] | undefined {
  const authorsElement = findElement(xml, 'authors');
  const listElement = findElement(xml, 'commentList');
  if (authorsElement === undefined || listElement === undefined) return undefined;
  const authors = childElements(authorsElement.body, 'author').map((element) =>
    decodeText(element.replace(/^<[^>]*>/, '').replace(/<\/[^>]*>$/, '')),
  );
  const notes: NoteData[] = [];
  for (const element of childElements(listElement.body, 'comment')) {
    const ref = attributeOf(element, 'ref');
    const authorId = Number(attributeOf(element, 'authorId'));
    if (
      ref === undefined ||
      parseCellKey(ref) === undefined ||
      !Number.isInteger(authorId) ||
      authorId < 0 ||
      authorId >= authors.length
    ) {
      return undefined;
    }
    const text = [...element.matchAll(/<(?:\w+:)?t\b[^>]*>([\s\S]*?)<\/(?:\w+:)?t\s*>/g)]
      .map((match) => decodeText(match[1] ?? ''))
      .join('');
    const author = authors[authorId];
    notes.push({
      ref,
      ...(author === undefined || author === '' ? {} : { author }),
      text,
    });
  }
  return notes;
}

/**
 * Computes the `x:Anchor` of a note box from its cell and size.
 */
function anchorOf(cell: { row: number; col: number }, width: number, height: number): string {
  const columns = Math.max(2, Math.round(width / 48));
  const rows = Math.max(3, Math.round(height / 15));
  const top = Math.max(0, cell.row - 1);
  return `${cell.col + 1}, 15, ${top}, 10, ${cell.col + 1 + columns}, 15, ${top + rows}, 4`;
}

/**
 * Serializes the VML drawing that holds the note boxes.
 *
 * @param notes Notes, in the same order as the comments part.
 * @param idmap Shape id block of the drawing (`o:idmap data`).
 * @returns The part's XML.
 */
export function serializeVml(notes: readonly NoteData[], idmap: number): string {
  const shapes = notes.map((note, index) => serializeShape(note, idmap * 1024 + 1 + index)).join('');
  return (
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ` +
    `xmlns:x="urn:schemas-microsoft-com:office:excel">` +
    `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${idmap}"/></o:shapelayout>` +
    `${NOTE_SHAPETYPE}${shapes}</xml>`
  );
}

/** Validates a positive finite box dimension, falling back to default. */
function validBoxDimension(value: number | undefined, fallback: number): number {
  return value !== undefined && Number.isFinite(value) && value > 0 ? value : fallback;
}

/**
 * Serializes one note box.
 *
 * @param note Note to draw.
 * @param shapeId Numeric shape id, unique in the drawing.
 * @returns The `v:shape` element.
 */
function serializeShape(note: NoteData, shapeId: number): string {
  const cell = parseCellKey(note.ref);
  if (cell === undefined) throw new Error(`Invalid comment cell reference: ${note.ref}`);
  const width = validBoxDimension(note.width, DEFAULT_COMMENT_SIZE.width);
  const height = validBoxDimension(note.height, DEFAULT_COMMENT_SIZE.height);
  const visible = note.visible === true;
  // Keep `z-index` strictly positive (`1..1024`) even at 1024+ notes.
  const zIndex = ((Math.max(1, shapeId) - 1) % 1024) + 1;
  return (
    `<v:shape id="_x0000_s${shapeId}" type="#_x0000_t202" ` +
    `style="position:absolute;margin-left:${(cell.col + 1) * 48}pt;margin-top:${cell.row * 15}pt;` +
    `width:${width}pt;height:${height}pt;z-index:${zIndex};visibility:${visible ? 'visible' : 'hidden'}" ` +
    `fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/>` +
    `<v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox>` +
    `<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>` +
    `<x:Anchor>${anchorOf(cell, width, height)}</x:Anchor><x:AutoFill>False</x:AutoFill>` +
    `<x:Row>${cell.row}</x:Row><x:Column>${cell.col}</x:Column>${visible ? '<x:Visible/>' : ''}</x:ClientData></v:shape>`
  );
}

/** What a note box says about its note. */
interface ShapeData {
  ref: string;
  visible: boolean;
  width: number | undefined;
  height: number | undefined;
}

/**
 * Reads the boxes of a VML drawing of notes.
 *
 * @param xml Part content.
 * @returns The shape id block and one entry per box; `undefined` when the drawing holds anything that is not a note.
 */
export function parseVml(xml: string): { idmap: number; shapes: ShapeData[] } | undefined {
  const idmap = Number(/<o:idmap\b[^>]*\bdata="(\d+)"/.exec(xml)?.[1]);
  if (!Number.isInteger(idmap)) return undefined;
  const shapes: ShapeData[] = [];
  for (const element of childElements(xml, 'shape')) {
    if (!/<x:ClientData\b[^>]*ObjectType="Note"/.test(element)) return undefined;
    const row = Number(/<x:Row>(\d+)<\/x:Row>/.exec(element)?.[1]);
    const col = Number(/<x:Column>(\d+)<\/x:Column>/.exec(element)?.[1]);
    if (!Number.isInteger(row) || !Number.isInteger(col)) return undefined;
    const style = attributeOf(element, 'style') ?? '';
    const width = Number(/(?:^|;)width:([\d.]+)pt/.exec(style)?.[1]);
    const height = Number(/(?:^|;)height:([\d.]+)pt/.exec(style)?.[1]);
    shapes.push({
      ref: toCellKey({ row, col }),
      visible: /visibility:visible/.test(style),
      width: Number.isFinite(width) && width !== DEFAULT_COMMENT_SIZE.width ? width : undefined,
      height: Number.isFinite(height) && height !== DEFAULT_COMMENT_SIZE.height ? height : undefined,
    });
  }
  return { idmap, shapes };
}

/**
 * Lifts the notes this application wrote out of the carried parts.
 *
 * @param model Workbook built from a file.
 */
export function extractComments(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    const relationships = sheet.preservedRelationships ?? [];
    const commentsRelationship = relationships.find(
      (entry) => entry.partName !== undefined && /\/relationships\/comments"/.test(entry.element),
    );
    const vmlRelationship = relationships.find(
      (entry) => entry.partName !== undefined && /\/relationships\/vmlDrawing"/.test(entry.element),
    );
    const commentsPart = commentsRelationship?.partName;
    const vmlPart = vmlRelationship?.partName;
    if (commentsPart === undefined || vmlPart === undefined) continue;
    const commentsBytes = model.preservedParts.get(commentsPart);
    const vmlBytes = model.preservedParts.get(vmlPart);
    if (commentsBytes === undefined || vmlBytes === undefined) continue;
    // Anything else hanging off these parts would be lost with them.
    if (model.preservedParts.has(relationshipsPartOf(commentsPart)) || model.preservedParts.has(relationshipsPartOf(vmlPart))) {
      continue;
    }
    // One comments part and one drawing: more than that is someone else's layout.
    if (relationships.filter((entry) => /\/relationships\/(comments|vmlDrawing)"/.test(entry.element)).length !== 2) continue;

    const commentsXml = strFromU8(commentsBytes);
    const vmlXml = strFromU8(vmlBytes);
    if (!hasStamp(commentsXml)) continue;
    const notes = parseCommentsPart(commentsXml);
    const drawing = parseVml(vmlXml);
    if (notes === undefined || drawing === undefined || drawing.shapes.length !== notes.length) continue;

    const merged: NoteData[] = notes.map((note) => {
      const shape = drawing.shapes.find((entry) => entry.ref === note.ref);
      return {
        ...note,
        ...(shape?.visible === true ? { visible: true } : {}),
        ...(shape?.width === undefined ? {} : { width: shape.width }),
        ...(shape?.height === undefined ? {} : { height: shape.height }),
      };
    });
    if (new Set(merged.map((note) => note.ref)).size !== merged.length) continue;
    if (serializeCommentsPart(merged) !== commentsXml || serializeVml(merged, drawing.idmap) !== vmlXml) continue;

    // The `legacyDrawing` that names the drawing has to be the one we remove.
    const vmlId = attributeOf(vmlRelationship!.element, 'Id');
    const legacy = sheet.preservedElements.get('legacyDrawing') ?? [];
    if (legacy.length !== 1 || attributeOf(legacy[0]!, 'r:id') !== vmlId) continue;

    sheet.comments = [...(sheet.comments ?? []), ...merged.map((note) => ({ id: nextCommentId(), ...note }))];
    for (const part of [commentsPart, vmlPart]) {
      model.preservedParts.delete(part);
      stripContentType(model, part);
    }
    sheet.preservedElements.delete('legacyDrawing');
    const remaining = relationships.filter((entry) => entry !== commentsRelationship && entry !== vmlRelationship);
    sheet.preservedRelationships = remaining.length === 0 ? undefined : remaining;
  }
}

/**
 * Adds our notes to a comments part someone else wrote.
 *
 * A note on a cell the part already comments replaces that comment, as setting a
 * note does in Excel.
 *
 * @param xml Carried comments part.
 * @param notes Notes to add.
 * @returns The merged part, or `undefined` when its structure is not one this merge understands.
 */
function mergeCommentsPart(xml: string, notes: readonly NoteData[]): string | undefined {
  if (!/<comments\b/.test(xml)) return undefined;
  const authorsElement = findElement(xml, 'authors');
  const listElement = findElement(xml, 'commentList');
  if (authorsElement === undefined || listElement === undefined || listElement.start < authorsElement.start) return undefined;

  const authorElements = childElements(authorsElement.body, 'author');
  const authorNames = authorElements.map((element) =>
    decodeText(element.replace(/^<[^>]*>/, '').replace(/<\/[^>]*>$/, '')),
  );
  const refs = new Set(notes.map((note) => note.ref));
  const kept = childElements(listElement.body, 'comment').filter((element) => !refs.has(attributeOf(element, 'ref') ?? ''));
  const added: string[] = [];
  const newAuthors: string[] = [];
  for (const note of notes) {
    const author = note.author ?? '';
    let index = authorNames.indexOf(author);
    if (index < 0) {
      index = authorNames.length;
      authorNames.push(author);
      newAuthors.push(`<author>${escapeBody(author)}</author>`);
    }
    added.push(
      `<comment ref="${note.ref}" authorId="${index}" shapeId="0"><text><t xml:space="preserve">${escapeBody(note.text)}</t></text></comment>`,
    );
  }

  const list = `<commentList${listElement.attributes}>${[...kept, ...added].join('')}</commentList>`;
  const authors = `<authors${authorsElement.attributes}>${[...authorElements, ...newAuthors].join('')}</authors>`;
  return (
    xml.slice(0, authorsElement.start) +
    authors +
    xml.slice(authorsElement.end, listElement.start) +
    list +
    xml.slice(listElement.end)
  );
}

/**
 * Adds our note boxes to a VML drawing someone else wrote.
 *
 * @param xml Carried VML drawing.
 * @param notes Notes to add.
 * @returns The merged drawing, or `undefined` when it has no closing root element.
 */
function mergeVml(xml: string, notes: readonly NoteData[]): string | undefined {
  const closing = xml.lastIndexOf('</xml>');
  if (closing < 0) return undefined;
  const cells = new Set(notes.map((note) => note.ref));
  let output = xml;
  for (const shape of childElements(xml, 'shape')) {
    if (!/<x:ClientData\b[^>]*ObjectType="Note"/.test(shape)) continue;
    const row = Number(/<x:Row>(\d+)<\/x:Row>/.exec(shape)?.[1]);
    const col = Number(/<x:Column>(\d+)<\/x:Column>/.exec(shape)?.[1]);
    if (Number.isInteger(row) && Number.isInteger(col) && cells.has(toCellKey({ row, col }))) {
      output = output.replace(shape, '');
    }
  }
  let maxId = 1024;
  for (const match of output.matchAll(/_x0000_s(\d+)/g)) maxId = Math.max(maxId, Number(match[1]));
  // Carried VML drawings from form controls may lack the `_x0000_t202` note shapetype.
  const shapetype = /id="_x0000_t202"/.test(output) ? '' : NOTE_SHAPETYPE;
  const shapes = notes.map((note, index) => serializeShape(note, maxId + 1 + index)).join('');
  const end = output.lastIndexOf('</xml>');
  return `${output.slice(0, end)}${shapetype}${shapes}${output.slice(end)}`;
}

/** Collects `o:idmap data="..."` values already used by any VML part in the archive. */
function usedVmlIdMaps(archive: Readonly<Record<string, Uint8Array>>): Set<number> {
  const used = new Set<number>();
  for (const [name, bytes] of Object.entries(archive)) {
    if (!name.endsWith('.vml')) continue;
    const xml = strFromU8(bytes);
    for (const match of xml.matchAll(/<o:idmap\b[^>]*\bdata="(\d+)"/g)) {
      const id = Number(match[1]);
      if (Number.isInteger(id)) used.add(id);
    }
  }
  return used;
}

/**
 * Applies modelled notes directly onto an already-decompressed archive map.
 *
 * @param archive Package entries, edited in place.
 * @param model Workbook owning the comments.
 * @param report Report receiving degradations when notes are invalid or unmergeable.
 * @returns `true` when at least one sheet's comments were written.
 */
export function applyCommentsArchive(
  archive: Record<string, Uint8Array>,
  model: WorkbookModel,
  report?: CompatibilityReport,
): boolean {
  if (!workbookHasComments(model)) return false;
  const sheetParts = sheetPartPaths(archive);
  const taken = [...Object.keys(archive), ...model.preservedParts.keys()];
  let commentsIndex = nextIndex(taken, COMMENTS_PART);
  let vmlIndex = nextIndex(taken, VML_PART);
  const usedIdMaps = usedVmlIdMaps(archive);
  let changed = false;

  const allocIdMap = (preferred: number): number => {
    let candidate = preferred;
    while (usedIdMaps.has(candidate)) candidate += 1;
    usedIdMaps.add(candidate);
    return candidate;
  };

  model.sheets.forEach((sheet: SheetModel, sheetIndex) => {
    const rawNotes = sheet.comments ?? [];
    const sheetPart = sheetParts[sheetIndex];
    if (rawNotes.length === 0 || sheetPart === undefined) return;

    // Validate cell refs without throwing and deduplicate refs (keeping latest note per cell).
    const deduped = new Map<string, NoteData>();
    for (const { id: _id, ...note } of rawNotes) {
      const parsed = parseCellKey(note.ref);
      if (parsed === undefined) {
        if (report !== undefined) reportDegradation(report, 'comments');
        continue;
      }
      const key = toCellKey(parsed);
      if (deduped.has(key) && report !== undefined) reportDegradation(report, 'comments');
      deduped.set(key, {
        ...note,
        ref: key,
        ...(note.width !== undefined && (!Number.isFinite(note.width) || note.width <= 0)
          ? { width: undefined }
          : {}),
        ...(note.height !== undefined && (!Number.isFinite(note.height) || note.height <= 0)
          ? { height: undefined }
          : {}),
      });
    }
    const notes = [...deduped.values()];
    if (notes.length === 0) return;

    const relationships = readRelationships(archive, sheetPart);
    const carriedComments = relationships.find(
      (entry) => entry.type === REL_COMMENTS && entry.part !== undefined && archive[entry.part] !== undefined,
    );
    const carriedVml = relationships.find(
      (entry) => entry.type === REL_VML && entry.part !== undefined && archive[entry.part] !== undefined,
    );

    const commentsXml =
      carriedComments === undefined
        ? serializeCommentsPart(notes)
        : mergeCommentsPart(strFromU8(archive[carriedComments.part!]!), notes);
    const vmlXml =
      carriedVml === undefined
        ? serializeVml(notes, allocIdMap(sheetIndex + 1))
        : mergeVml(strFromU8(archive[carriedVml.part!]!), notes);
    if (commentsXml === undefined || vmlXml === undefined) {
      if (report !== undefined) reportDegradation(report, 'comments');
      return;
    }

    if (carriedComments === undefined) {
      const partName = `xl/comments${commentsIndex}.xml`;
      commentsIndex += 1;
      archive[partName] = strToU8(commentsXml);
      ensureContentType(archive, partName, CT_COMMENTS);
      addRelationship(archive, sheetPart, {
        id: freeRelationshipId(relationships, 'cfcm'),
        type: REL_COMMENTS,
        target: relativeTarget(sheetPart, partName),
      });
    } else {
      archive[carriedComments.part!] = strToU8(commentsXml);
    }

    if (carriedVml === undefined) {
      const partName = `xl/drawings/vmlDrawing${vmlIndex}.vml`;
      vmlIndex += 1;
      archive[partName] = strToU8(vmlXml);
      ensureDefaultContentType(archive, 'vml', CT_VML);
      const id = freeRelationshipId(relationships, 'cfvm');
      addRelationship(archive, sheetPart, { id, type: REL_VML, target: relativeTarget(sheetPart, partName) });
      let sheetXml = removeWorksheetChildren(strFromU8(archive[sheetPart]!), 'legacyDrawing');
      sheetXml = ensureRootNamespace(sheetXml, 'r', NS_R);
      sheetXml = insertWorksheetChild(sheetXml, 'legacyDrawing', `<legacyDrawing r:id="${id}"/>`);
      archive[sheetPart] = strToU8(sheetXml);
    } else {
      archive[carriedVml.part!] = strToU8(vmlXml);
    }
    changed = true;
  });

  return changed;
}

/**
 * Writes modelled notes into a package after the hybrid patches.
 *
 * @param bytes Package produced by the hybrid writer.
 * @param model Workbook owning the comments.
 * @param report Report receiving a degradation when a carried part could not take our notes.
 * @returns The package with the comment parts attached.
 */
export function applyComments(bytes: Uint8Array, model: WorkbookModel, report?: CompatibilityReport): Uint8Array {
  if (!workbookHasComments(model)) return bytes;
  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    if (report !== undefined) reportDegradation(report, 'comments');
    return bytes;
  }
  if (!applyCommentsArchive(archive, model, report)) return bytes;
  return zipSync(archive, { level: 6 });
}
