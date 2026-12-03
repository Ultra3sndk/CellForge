/**
 * Pictures and shapes: lifted from a package into the model, written back into
 * the sheet's drawing part beside the charts.
 *
 * Fidelity rule: only objects this application wrote are lifted. An anchor must
 * carry the CellForge stamp on its `cNvPr` *and* re-serialize byte for byte from
 * what was parsed out of it; a picture also needs its media part to be a
 * raster format we recognize. Everything else — a grouped shape, a connector,
 * SmartArt, a form control, a picture Excel dressed with effects — stays in the
 * carried drawing, anchor for anchor, with its media, untouched.
 *
 * A sheet has one drawing part. Charts are written first (`applyCharts`), then
 * this module appends its anchors to whatever the part already holds, so the
 * two coexist and so does carried foreign content.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';
import {
  DRAWING_SHAPE_PRESETS,
  nextDrawingId,
  sniffImage,
  type ChartAnchorModel,
  type ChartAnchorPoint,
  type DrawingImageFormat,
  type DrawingObjectModel,
  type DrawingShapePreset,
  type WorkbookModel,
} from '@cellforge/model';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  NS_A,
  NS_R,
  NS_XDR,
  addRelationship,
  drawingStamp,
  ensureContentType,
  ensureDefaultContentType,
  escapeAttr,
  escapeBody,
  freeRelationshipId,
  hasStamp,
  ensureRootNamespace,
  insertWorksheetChild,
  isTargeted,
  nextIndex,
  readRelationships,
  relationshipsPartOf,
  relativeTarget,
  removeWorksheetChildren,
  resolveTarget,
  sheetPartPaths,
  stripContentType,
  worksheetChildren,
} from './package-parts.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import {
  assertXmlBudget,
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  findElement,
} from './xml-text.js';

const NS_CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const REL_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const DRAWING_PART = /^xl\/drawings\/drawing(\d+)\.xml$/;
const MEDIA_PART = /^xl\/media\/image(\d+)\./;

/** Extension and content type each picture format is written under. */
const IMAGE_FORMATS: Record<DrawingImageFormat, { extension: string; contentType: string }> = {
  png: { extension: 'png', contentType: 'image/png' },
  jpeg: { extension: 'jpeg', contentType: 'image/jpeg' },
  gif: { extension: 'gif', contentType: 'image/gif' },
  bmp: { extension: 'bmp', contentType: 'image/bmp' },
};

/** Default `lang` and size of text in a shape, as Excel writes a new one. */
const TEXT_PROPERTIES = 'lang="en-US" sz="1100"';

/**
 * Reports whether the workbook holds at least one modelled picture or shape.
 *
 * @param model Workbook to inspect.
 * @returns `true` when a sheet carries drawing objects.
 */
export function workbookHasDrawings(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.drawings?.length ?? 0) > 0);
}

/** What an anchor states beyond the model object: the ids that tie it to its part. */
interface ParsedAnchor {
  drawing: Omit<DrawingObjectModel, 'id'>;
  /** The `cNvPr` id. */
  shapeId: number;
  /** Relationship id of the picture, for pictures. */
  relId?: string;
}

function finiteNonNegative(value: number | undefined): number {
  return value !== undefined && Number.isFinite(value) && value >= 0 ? Math.trunc(value) : 0;
}

function serializePoint(point: ChartAnchorPoint): string {
  return (
    `<xdr:col>${finiteNonNegative(point.col)}</xdr:col><xdr:colOff>${finiteNonNegative(point.colOff)}</xdr:colOff>` +
    `<xdr:row>${finiteNonNegative(point.row)}</xdr:row><xdr:rowOff>${finiteNonNegative(point.rowOff)}</xdr:rowOff>`
  );
}

function serializeNonVisual(drawing: Omit<DrawingObjectModel, 'id'>, shapeId: number): string {
  const description = drawing.description === undefined ? '' : ` descr="${escapeAttr(drawing.description)}"`;
  return `<xdr:cNvPr id="${shapeId}" name="${escapeAttr(drawing.name)}"${description}>${drawingStamp()}</xdr:cNvPr>`;
}

function serializeTransform(anchor: ChartAnchorModel): string {
  const cx = anchor.kind === 'oneCell' ? finiteNonNegative(anchor.ext?.cx) : 0;
  const cy = anchor.kind === 'oneCell' ? finiteNonNegative(anchor.ext?.cy) : 0;
  return `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
}

function serializeShapeText(text: string): string {
  const paragraphs = text.split('\n').map((line) =>
    line === ''
      ? `<a:p><a:pPr algn="ctr"/><a:endParaRPr ${TEXT_PROPERTIES}/></a:p>`
      : `<a:p><a:pPr algn="ctr"/><a:r><a:rPr ${TEXT_PROPERTIES}/><a:t>${escapeBody(line)}</a:t></a:r></a:p>`,
  );
  return (
    `<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="ctr"/><a:lstStyle/>` +
    `${paragraphs.join('')}</xdr:txBody>`
  );
}

/**
 * Serializes one anchor, the form {@link parseDrawingAnchor} reads back.
 *
 * @param drawing Object to write.
 * @param shapeId The `cNvPr` id, unique inside the drawing part.
 * @param relId Relationship id of the picture, for pictures.
 * @returns The anchor element.
 */
export function serializeDrawingAnchor(
  drawing: Omit<DrawingObjectModel, 'id'>,
  shapeId: number,
  relId?: string,
): string {
  const anchor = drawing.anchor;
  const from = `<xdr:from>${serializePoint(anchor.from)}</xdr:from>`;
  let content: string;
  if (drawing.kind === 'image') {
    const blip = relId !== undefined && relId !== '' ? `<a:blip r:embed="${escapeAttr(relId)}"/>` : '<a:blip/>';
    content =
      `<xdr:pic><xdr:nvPicPr>${serializeNonVisual(drawing, shapeId)}` +
      `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
      `<xdr:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
      `<xdr:spPr>${serializeTransform(anchor)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`;
  } else {
    const shape = drawing.shape;
    const fill =
      shape?.fill === undefined
        ? '<a:noFill/>'
        : `<a:solidFill><a:srgbClr val="${escapeAttr(shape.fill)}"/></a:solidFill>`;
    const width =
      shape?.lineWidth === undefined || !Number.isFinite(shape.lineWidth)
        ? ''
        : ` w="${Math.max(0, Math.trunc(shape.lineWidth))}"`;
    const line =
      shape?.line === undefined
        ? `<a:ln${width}><a:noFill/></a:ln>`
        : `<a:ln${width}><a:solidFill><a:srgbClr val="${escapeAttr(shape.line)}"/></a:solidFill></a:ln>`;
    const preset = escapeAttr(shape?.preset ?? 'rect');
    content =
      `<xdr:sp macro="" textlink=""><xdr:nvSpPr>${serializeNonVisual(drawing, shapeId)}<xdr:cNvSpPr/></xdr:nvSpPr>` +
      `<xdr:spPr>${serializeTransform(anchor)}<a:prstGeom prst="${preset}"><a:avLst/></a:prstGeom>${fill}${line}</xdr:spPr>` +
      `${shape?.text === undefined ? '' : serializeShapeText(shape.text)}</xdr:sp>`;
  }
  if (anchor.kind === 'twoCell' && anchor.to !== undefined) {
    return `<xdr:twoCellAnchor>${from}<xdr:to>${serializePoint(anchor.to)}</xdr:to>${content}<xdr:clientData/></xdr:twoCellAnchor>`;
  }
  const cx = finiteNonNegative(anchor.ext?.cx);
  const cy = finiteNonNegative(anchor.ext?.cy);
  return `<xdr:oneCellAnchor>${from}<xdr:ext cx="${cx}" cy="${cy}"/>${content}<xdr:clientData/></xdr:oneCellAnchor>`;
}

function readPoint(xml: string | undefined): ChartAnchorPoint | undefined {
  if (xml === undefined) return undefined;
  const read = (tag: string): number | undefined => {
    const match = new RegExp(`<xdr:${tag}>(\\d+)</xdr:${tag}>`).exec(xml);
    return match?.[1] === undefined ? undefined : Number(match[1]);
  };
  const col = read('col');
  const colOff = read('colOff');
  const row = read('row');
  const rowOff = read('rowOff');
  if (col === undefined || colOff === undefined || row === undefined || rowOff === undefined) return undefined;
  return { col, row, colOff, rowOff };
}

/**
 * Reads an anchor this application would write.
 *
 * Anything it does not recognize returns `undefined`; whether what it did read
 * is the whole anchor is decided by comparing a re-serialization, not here.
 *
 * @param xml One anchor element.
 * @returns The object and the ids that tie it to its part, or `undefined`.
 */
export function parseDrawingAnchor(xml: string): ParsedAnchor | undefined {
  const twoCell = xml.startsWith('<xdr:twoCellAnchor>');
  if (!twoCell && !xml.startsWith('<xdr:oneCellAnchor>')) return undefined;
  const from = readPoint(childElement(xml, 'from'));
  if (from === undefined) return undefined;
  let anchor: ChartAnchorModel;
  if (twoCell) {
    const to = readPoint(childElement(xml, 'to'));
    if (to === undefined) return undefined;
    anchor = { kind: 'twoCell', from, to };
  } else {
    const ext = /^<xdr:oneCellAnchor><xdr:from>[\s\S]*?<\/xdr:from><xdr:ext cx="(\d+)" cy="(\d+)"\/>/.exec(xml);
    if (ext?.[1] === undefined || ext[2] === undefined) return undefined;
    anchor = { kind: 'oneCell', from, ext: { cx: Number(ext[1]), cy: Number(ext[2]) } };
  }

  const properties = /<xdr:cNvPr id="(\d+)" name="([^"]*)"(?: descr="([^"]*)")?>/.exec(xml);
  if (properties?.[1] === undefined || properties[2] === undefined) return undefined;
  const shapeId = Number(properties[1]);
  const name = decodeText(properties[2]);
  const description = properties[3] === undefined ? undefined : decodeText(properties[3]);
  const common = { name, ...(description === undefined ? {} : { description }), anchor };

  if (/<xdr:pic>/.test(xml)) {
    const relId = /<a:blip r:embed="([^"]+)"\/>/.exec(xml)?.[1];
    if (relId === undefined) return undefined;
    // The picture's bytes come from the media part; the caller fills them in.
    return { drawing: { kind: 'image', ...common }, shapeId, relId };
  }
  if (!/<xdr:sp macro="" textlink="">/.test(xml)) return undefined;

  const preset = /<a:prstGeom prst="(\w+)">/.exec(xml)?.[1];
  if (preset === undefined || !DRAWING_SHAPE_PRESETS.includes(preset as DrawingShapePreset)) return undefined;
  const spPr = childElement(xml, 'spPr') ?? '';
  const fill = /<a:solidFill><a:srgbClr val="([0-9A-F]{6})"\/><\/a:solidFill><a:ln\b/.exec(spPr)?.[1];
  const outline = /<a:ln(?: w="(\d+)")?>(<a:noFill\/>|<a:solidFill><a:srgbClr val="([0-9A-F]{6})"\/><\/a:solidFill>)<\/a:ln>/.exec(spPr);
  if (outline === null) return undefined;
  const paragraphs = childElements(childElement(xml, 'txBody') ?? '', 'p').map((paragraph) => {
    const run = /<a:t>([\s\S]*?)<\/a:t>/.exec(paragraph)?.[1];
    return run === undefined ? '' : decodeText(run);
  });
  const text = paragraphs.length === 0 ? undefined : paragraphs.join('\n');
  return {
    drawing: {
      kind: 'shape',
      ...common,
      shape: {
        preset: preset as DrawingShapePreset,
        ...(fill === undefined ? {} : { fill }),
        ...(outline[3] === undefined ? {} : { line: outline[3] }),
        ...(outline[1] === undefined ? {} : { lineWidth: Number(outline[1]) }),
        ...(text === undefined || text === '' ? {} : { text }),
      },
    },
    shapeId,
  };
}

/**
 * Direct child anchors/elements of `<wsDr>` in document order (handles `xdr:`,
 * default-namespace unprefixed anchors, and `<mc:AlternateContent>` alike).
 */
function anchorsInOrder(xml: string): { text: string; start: number }[] {
  assertXmlBudget(xml, 'drawing part');
  return directChildren(xml).map((child) => ({
    text: xml.slice(child.start, child.end),
    start: child.start,
  }));
}

/**
 * Lifts the pictures and shapes this application wrote out of the carried parts.
 *
 * Runs after the charts were lifted, so the drawing it sees is what the charts
 * left behind.
 *
 * @param model Workbook built from a file.
 */
export function extractDrawings(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    const relationship = (sheet.preservedRelationships ?? []).find(
      (entry) => entry.partName !== undefined && DRAWING_PART.test(entry.partName),
    );
    const partName = relationship?.partName;
    const bytes = partName === undefined ? undefined : model.preservedParts.get(partName);
    if (partName === undefined || bytes === undefined) continue;
    const xml = strFromU8(bytes);
    if (!hasStamp(xml)) continue;

    const relsName = relationshipsPartOf(partName);
    const relsBytes = model.preservedParts.get(relsName);
    const relsXml = relsBytes === undefined ? '' : strFromU8(relsBytes);
    const imageParts = new Map<string, string>();
    for (const element of childElements(relsXml, 'Relationship')) {
      const id = attributeOf(element, 'Id');
      const target = attributeOf(element, 'Target');
      if (id === undefined || target === undefined || attributeOf(element, 'TargetMode') === 'External') continue;
      if (!(attributeOf(element, 'Type') ?? '').endsWith('/image')) continue;
      const resolved = resolveTarget(partName, target);
      if (resolved !== undefined) imageParts.set(id, resolved);
    }

    const lifted: { object: DrawingObjectModel; anchor: { text: string; start: number }; relId?: string; media?: string }[] = [];
    for (const anchor of anchorsInOrder(xml)) {
      if (!hasStamp(anchor.text)) continue;
      const parsed = parseDrawingAnchor(anchor.text);
      if (parsed === undefined) continue;

      let object: DrawingObjectModel;
      let media: string | undefined;
      if (parsed.drawing.kind === 'image') {
        media = parsed.relId === undefined ? undefined : imageParts.get(parsed.relId);
        const data = media === undefined ? undefined : model.preservedParts.get(media);
        const info = data === undefined ? undefined : sniffImage(data);
        if (data === undefined || info === undefined) continue;
        object = { id: nextDrawingId(), ...parsed.drawing, image: { format: info.format, data } };
      } else {
        object = { id: nextDrawingId(), ...parsed.drawing };
      }
      const { id: _id, ...content } = object;
      if (serializeDrawingAnchor(content, parsed.shapeId, parsed.relId) !== anchor.text) continue;
      lifted.push({ object, anchor, ...(parsed.relId === undefined ? {} : { relId: parsed.relId }), ...(media === undefined ? {} : { media }) });
    }
    if (lifted.length === 0) continue;

    // Cut the lifted anchors out of the part; what is left is byte for byte what
    // was there, so foreign anchors do not move.
    let remainder = xml;
    for (const entry of [...lifted].sort((left, right) => right.anchor.start - left.anchor.start)) {
      remainder = remainder.slice(0, entry.anchor.start) + remainder.slice(entry.anchor.start + entry.anchor.text.length);
    }
    sheet.drawings = [...(sheet.drawings ?? []), ...lifted.map((entry) => entry.object)];

    // Their relationships go too — unless a remaining anchor still names them.
    let nextRels = relsXml;
    for (const entry of lifted) {
      if (entry.relId === undefined || remainder.includes(`"${entry.relId}"`)) continue;
      for (const element of childElements(nextRels, 'Relationship')) {
        if (attributeOf(element, 'Id') === entry.relId) nextRels = nextRels.replace(element, '');
      }
    }
    const remainingAnchors = anchorsInOrder(remainder).length;
    const remainingRelationships = childElements(nextRels, 'Relationship').length;

    if (remainingAnchors === 0 && remainingRelationships === 0) {
      model.preservedParts.delete(partName);
      model.preservedParts.delete(relsName);
      stripContentType(model, partName);
      sheet.preservedRelationships = (sheet.preservedRelationships ?? []).filter((entry) => entry.partName !== partName);
      if (sheet.preservedRelationships.length === 0) delete sheet.preservedRelationships;
      sheet.preservedElements.delete('drawing');
    } else {
      model.preservedParts.set(partName, strToU8(remainder));
      if (relsBytes !== undefined) {
        if (remainingRelationships === 0) model.preservedParts.delete(relsName);
        else model.preservedParts.set(relsName, strToU8(nextRels));
      }
    }

    // A picture nobody points at any more is not carried.
    for (const entry of lifted) {
      if (entry.media === undefined || isTargeted(model.preservedParts, entry.media, new Set())) continue;
      model.preservedParts.delete(entry.media);
      stripContentType(model, entry.media);
    }
  }
}

function ensureDrawingNamespaces(attributes: string): string {
  let result = attributes;
  for (const [name, uri] of [
    ['xmlns:xdr', NS_XDR],
    ['xmlns:a', NS_A],
    ['xmlns:c', NS_CHART],
    ['xmlns:r', NS_R],
  ] as const) {
    if (!result.includes(`${name}=`)) result += ` ${name}="${uri}"`;
  }
  return result;
}

/**
 * Applies modelled pictures and shapes directly onto an already-decompressed archive map.
 *
 * @param archive Package entries, edited in place.
 * @param model Workbook owning the drawing objects.
 * @param report Report receiving degradations when an object or carried drawing cannot be written.
 * @returns `true` when at least one drawing was written.
 */
export function applyDrawingsArchive(
  archive: Record<string, Uint8Array>,
  model: WorkbookModel,
  report?: CompatibilityReport,
): boolean {
  if (!workbookHasDrawings(model)) return false;
  const sheetParts = sheetPartPaths(archive);
  const taken = [...Object.keys(archive), ...model.preservedParts.keys()];
  let drawingIndex = nextIndex(taken, DRAWING_PART);
  let mediaIndex = nextIndex(taken, MEDIA_PART);
  const mediaOf = new Map<Uint8Array, string>();
  let changed = false;

  model.sheets.forEach((sheet, sheetIndex) => {
    const objects = sheet.drawings ?? [];
    const sheetPart = sheetParts[sheetIndex];
    if (objects.length === 0 || sheetPart === undefined) return;

    const relationships = readRelationships(archive, sheetPart);
    const existing = relationships.find(
      (entry) => entry.type === REL_DRAWING && entry.part !== undefined && archive[entry.part] !== undefined,
    );
    const carried = existing === undefined ? undefined : strFromU8(archive[existing.part!]!);
    const root = carried === undefined ? undefined : findElement(carried, 'wsDr');
    if (existing !== undefined && (carried === undefined || root === undefined)) {
      if (report !== undefined) reportDegradation(report, 'drawings');
      return;
    }

    let drawingPart: string;
    let relationshipId: string;
    if (existing !== undefined) {
      drawingPart = existing.part!;
      relationshipId = existing.id;
    } else {
      drawingPart = `xl/drawings/drawing${drawingIndex}.xml`;
      drawingIndex += 1;
      relationshipId = freeRelationshipId(relationships, 'cfdw');
    }

    let body = root?.body ?? '';
    let nextShapeId = 1;
    for (const match of (carried ?? '').matchAll(/<(?:\w+:)?cNvPr\b[^>]*>/g)) {
      const id = Number(attributeOf(match[0], 'id'));
      if (Number.isFinite(id)) nextShapeId = Math.max(nextShapeId, id + 1);
    }

    const drawingRelationships = existing === undefined ? [] : readRelationships(archive, drawingPart);
    const usedIds = new Set(drawingRelationships.map((entry) => entry.id));
    let addedCount = 0;
    for (const object of objects) {
      let relId: string | undefined;
      if (object.kind === 'image') {
        if (object.image === undefined) {
          if (report !== undefined) reportDegradation(report, 'drawings');
          continue;
        }
        let media = mediaOf.get(object.image.data);
        if (media === undefined) {
          const format = IMAGE_FORMATS[object.image.format];
          media = `xl/media/image${mediaIndex}.${format.extension}`;
          mediaIndex += 1;
          mediaOf.set(object.image.data, media);
          archive[media] = new Uint8Array(object.image.data);
          ensureDefaultContentType(archive, format.extension, format.contentType);
        }
        let counter = 1;
        while (usedIds.has(`cfim${counter}`)) counter += 1;
        relId = `cfim${counter}`;
        usedIds.add(relId);
        addRelationship(archive, drawingPart, { id: relId, type: REL_IMAGE, target: relativeTarget(drawingPart, media) });
      }
      const { id: _id, ...content } = object;
      body += serializeDrawingAnchor(content, nextShapeId, relId);
      nextShapeId += 1;
      addedCount += 1;
    }
    if (addedCount === 0) return;

    const attributes = ensureDrawingNamespaces(root?.attributes ?? '');
    archive[drawingPart] =
      carried === undefined || root === undefined
        ? strToU8(`<xdr:wsDr${attributes}>${body}</xdr:wsDr>`)
        : strToU8(`${carried.slice(0, root.start)}<xdr:wsDr${attributes}>${body}</xdr:wsDr>${carried.slice(root.end)}`);
    ensureContentType(archive, drawingPart, CT_DRAWING);

    if (existing === undefined) {
      addRelationship(archive, sheetPart, {
        id: relationshipId,
        type: REL_DRAWING,
        target: relativeTarget(sheetPart, drawingPart),
      });
    }
    // Replace any dangling `<drawing>` element when creating a fresh drawing,
    // or ensure `<drawing r:id="..."/>` points at `relationshipId`.
    let sheetXml = strFromU8(archive[sheetPart]!);
    const existingDrawingTag = worksheetChildren(sheetXml).find((child) => child.name === 'drawing');
    const existingDrawingId =
      existingDrawingTag === undefined
        ? undefined
        : attributeOf(sheetXml.slice(existingDrawingTag.start, existingDrawingTag.end), 'r:id');
    if (existingDrawingId !== relationshipId) {
      sheetXml = removeWorksheetChildren(sheetXml, 'drawing');
      sheetXml = ensureRootNamespace(sheetXml, 'r', NS_R);
      sheetXml = insertWorksheetChild(sheetXml, 'drawing', `<drawing r:id="${relationshipId}"/>`);
      archive[sheetPart] = strToU8(sheetXml);
    }
    changed = true;
  });

  return changed;
}

/**
 * Writes modelled pictures and shapes into a package after the hybrid patches.
 *
 * @param bytes Package produced by the hybrid writer, charts included.
 * @param model Workbook owning the drawing objects.
 * @param report Report receiving a degradation when a carried drawing could not take our objects.
 * @returns The package with the objects appended to each sheet's drawing.
 */
export function applyDrawings(bytes: Uint8Array, model: WorkbookModel, report?: CompatibilityReport): Uint8Array {
  if (!workbookHasDrawings(model)) return bytes;
  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    if (report !== undefined) reportDegradation(report, 'drawings');
    return bytes;
  }
  if (!applyDrawingsArchive(archive, model, report)) return bytes;
  return zipSync(archive, { level: 6 });
}
