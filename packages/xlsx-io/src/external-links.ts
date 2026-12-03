/**
 * Links to other workbooks: lifted from `xl/externalLinks/` into the model and
 * written back as the parts a link needs — `externalLinkN.xml`, its
 * relationship to the other file, the workbook relationship and the
 * `<externalReferences>` element that numbers them.
 *
 * Fidelity rule: a link is lifted only when it is a plain workbook link — one
 * `externalBook`, one `externalLinkPath` relationship, nothing else hanging off
 * the part — and **every** link of the workbook is such a link. Formulas name a
 * link by its position (`[2]`), so lifting some and carrying the others would
 * renumber the carried ones. A lifted link keeps the part exactly as the file
 * held it until the model changes; only then is the part regenerated.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';
import {
  compareCachedCells,
  externalLinkFingerprint,
  nextExternalLinkId,
  parseCellKey,
  toCellKey,
  type ExternalCellModel,
  type ExternalDefinedNameModel,
  type ExternalLinkModel,
  type ExternalSheetCacheModel,
  type WorkbookModel,
} from '@cellforge/model';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  addRelationship,
  ensureContentType,
  escapeAttr,
  escapeBody,
  freeRelationshipId,
  nextIndex,
  NS_MAIN,
  NS_R,
  NS_REL,
  readRelationships,
  relationshipsPartOf,
  relativeTarget,
  stripContentType,
} from './package-parts.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import { assertXmlBudget, attributeOf, childElement, childElements, decodeText, findElement } from './xml-text.js';

const REL_EXTERNAL_LINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink';
const REL_EXTERNAL_LINK_PATH = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath';
const CT_EXTERNAL_LINK = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml';
const LINK_PART = /^xl\/externalLinks\/externalLink(\d+)\.xml$/;

/**
 * Reports whether the workbook holds at least one modelled external link.
 *
 * @param model Workbook to inspect.
 * @returns `true` when links are modelled.
 */
export function workbookHasExternalLinks(model: WorkbookModel): boolean {
  return (model.externalLinks?.length ?? 0) > 0;
}

/**
 * Serializes the part of one link.
 *
 * @param link Link to write.
 * @returns The `externalLinkN.xml` content.
 */
export function serializeExternalLink(link: ExternalLinkModel): string {
  const names = [...link.sheetNames];
  for (const sheet of link.cache) {
    if (!names.some((name) => name.toLowerCase() === sheet.sheet.toLowerCase())) names.push(sheet.sheet);
  }
  const indexOf = (sheet: string): number => names.findIndex((name) => name.toLowerCase() === sheet.toLowerCase());

  const sheetNames = `<sheetNames>${names.map((name) => `<sheetName val="${escapeAttr(name)}"/>`).join('')}</sheetNames>`;
  const definedNames =
    link.definedNames === undefined || link.definedNames.length === 0
      ? ''
      : `<definedNames>${link.definedNames
          .map(
            (name) =>
              `<definedName name="${escapeAttr(name.name)}"` +
              `${name.refersTo === undefined ? '' : ` refersTo="${escapeAttr(name.refersTo)}"`}` +
              `${name.sheetId === undefined ? '' : ` sheetId="${name.sheetId}"`}/>`,
          )
          .join('')}</definedNames>`;
  const data = link.cache
    .map((sheet) => {
      const rows = new Map<number, string[]>();
      for (const cell of [...sheet.cells].sort(compareCachedCells)) {
        const ref = parseCellKey(cell.ref);
        if (ref === undefined) continue;
        const list = rows.get(ref.row) ?? [];
        list.push(serializeCell(cell));
        rows.set(ref.row, list);
      }
      const body = [...rows].map(([row, cells]) => `<row r="${row + 1}">${cells.join('')}</row>`).join('');
      return `<sheetData sheetId="${indexOf(sheet.sheet)}"${sheet.refreshError === true ? ' refreshError="1"' : ''}>${body}</sheetData>`;
    })
    .join('');
  const dataSet = data === '' ? '' : `<sheetDataSet>${data}</sheetDataSet>`;
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<externalLink xmlns="${NS_MAIN}"><externalBook xmlns:r="${NS_R}" r:id="rId1">` +
    `${sheetNames}${definedNames}${dataSet}</externalBook></externalLink>`
  );
}

/**
 * Serializes one cached cell.
 *
 * @param cell Cell to write.
 * @returns The `<cell>` element.
 */
function serializeCell(cell: ExternalCellModel): string {
  const key = toCellKey(parseCellKey(cell.ref)!);
  switch (cell.t) {
    case 'n':
      return `<cell r="${key}"><v>${String(cell.v)}</v></cell>`;
    case 'b':
      return `<cell r="${key}" t="b"><v>${cell.v === true || cell.v === 1 ? 1 : 0}</v></cell>`;
    case 'e':
      return `<cell r="${key}" t="e"><v>${escapeBody(String(cell.v))}</v></cell>`;
    default:
      return `<cell r="${key}" t="str"><v>${escapeBody(String(cell.v))}</v></cell>`;
  }
}

/**
 * Serializes the relationships of one link: the path of the other workbook.
 *
 * @param link Link to write.
 * @returns The `externalLinkN.xml.rels` content.
 */
export function serializeExternalLinkRelationships(link: ExternalLinkModel): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${REL_EXTERNAL_LINK_PATH}" ` +
    `Target="${escapeAttr(link.target)}" TargetMode="External"/></Relationships>`
  );
}

/**
 * Reads the part of one link.
 *
 * @param xml `externalLinkN.xml` content.
 * @param relationshipsXml Its `.rels` content.
 * @returns The link, or `undefined` when this is not a plain workbook link.
 */
export function parseExternalLink(xml: string, relationshipsXml: string): ExternalLinkModel | undefined {
  assertXmlBudget(xml, 'externalLink');
  assertXmlBudget(relationshipsXml, 'externalLink.rels');
  const root = findElement(xml, 'externalLink');
  const book = findElement(xml, 'externalBook');
  if (root === undefined || book === undefined) return undefined;
  // A DDE or OLE link is the same part name for another kind of link.
  if (/<(?:\w+:)?(?:ddeLink|oleLink)\b/.test(root.body)) return undefined;

  const relationships = childElements(relationshipsXml, 'Relationship');
  if (relationships.length !== 1) return undefined;
  const relationship = relationships[0]!;
  if (attributeOf(relationship, 'Type') !== REL_EXTERNAL_LINK_PATH) return undefined;
  const target = attributeOf(relationship, 'Target');
  const id = attributeOf(`<x ${book.attributes}>`, 'r:id');
  if (target === undefined || id === undefined || id !== attributeOf(relationship, 'Id')) return undefined;

  const namesElement = findElement(book.body, 'sheetNames');
  const sheetNames = namesElement === undefined
    ? []
    : childElements(namesElement.body, 'sheetName').map((element) => decodeText(attributeOf(element, 'val') ?? ''));

  const names = findElement(book.body, 'definedNames');
  const definedNames: ExternalDefinedNameModel[] = [];
  for (const element of names === undefined ? [] : childElements(names.body, 'definedName')) {
    const name = attributeOf(element, 'name');
    if (name === undefined) return undefined;
    const refersTo = attributeOf(element, 'refersTo');
    const rawSheetId = attributeOf(element, 'sheetId');
    const parsedSheetId =
      rawSheetId !== undefined && rawSheetId.trim() !== '' && Number.isInteger(Number(rawSheetId)) && Number(rawSheetId) >= 0
        ? Number(rawSheetId)
        : undefined;
    definedNames.push({
      name: decodeText(name),
      ...(refersTo === undefined ? {} : { refersTo: decodeText(refersTo) }),
      ...(parsedSheetId === undefined ? {} : { sheetId: parsedSheetId }),
    });
  }

  const cache: ExternalSheetCacheModel[] = [];
  const dataSet = findElement(book.body, 'sheetDataSet');
  for (const sheetData of dataSet === undefined ? [] : childElements(dataSet.body, 'sheetData')) {
    const rawSheetId = attributeOf(sheetData, 'sheetId');
    if (rawSheetId === undefined || rawSheetId.trim() === '') return undefined;
    const sheetId = Number(rawSheetId);
    const sheet = sheetNames[sheetId];
    if (!Number.isInteger(sheetId) || sheet === undefined) return undefined;
    const cells: ExternalCellModel[] = [];
    for (const element of childElements(sheetData, 'cell')) {
      const cell = parseCell(element);
      if (cell === 'invalid') return undefined;
      if (cell !== undefined) cells.push(cell);
    }
    const refreshError = attributeOf(sheetData, 'refreshError');
    cache.push({
      sheet,
      cells,
      ...(refreshError === '1' || refreshError === 'true' ? { refreshError: true } : {}),
    });
  }

  return {
    id: nextExternalLinkId(),
    target: decodeText(target),
    sheetNames,
    cache,
    ...(definedNames.length === 0 ? {} : { definedNames }),
  };
}

/**
 * Reads one cached cell.
 *
 * @param element `<cell>` element.
 * @returns The cell; `undefined` for a cell without a value; `'invalid'` for one this reader cannot interpret.
 */
function parseCell(element: string): ExternalCellModel | 'invalid' | undefined {
  const ref = attributeOf(element, 'r');
  const key = ref === undefined ? undefined : parseCellKey(ref);
  if (ref === undefined || key === undefined) return 'invalid';
  const valueElement = childElement(element, 'v');
  if (valueElement === undefined) return undefined;
  const text = decodeText(valueElement.replace(/^<[^>]*>/, '').replace(/<\/[^>]*>$/, ''));
  const type = attributeOf(element.slice(0, element.indexOf('>') + 1), 't') ?? 'n';
  const canonical = toCellKey(key);
  switch (type) {
    case 'n': {
      const value = Number(text);
      return text.trim() === '' || !Number.isFinite(value) ? 'invalid' : { ref: canonical, t: 'n', v: value };
    }
    case 'b':
      return { ref: canonical, t: 'b', v: text.trim() === '1' || text.trim().toLowerCase() === 'true' };
    case 'e':
      return { ref: canonical, t: 'e', v: text };
    case 'str':
      return { ref: canonical, t: 's', v: text };
    default:
      return 'invalid';
  }
}

/**
 * Lifts the links out of the carried parts into {@link WorkbookModel.externalLinks}.
 *
 * Nothing is lifted unless every link can be: see the module comment.
 *
 * @param model Workbook built from a file.
 */
export function extractExternalLinks(model: WorkbookModel): void {
  const element = (model.preservedWorkbookElements.get('externalReferences') ?? [])[0];
  if (element === undefined) return;
  const references = childElements(element, 'externalReference');
  if (references.length === 0) return;

  const lifted: { link: ExternalLinkModel; part: string; xml: string; rels: string; relationshipId: string }[] = [];
  for (const reference of references) {
    const relationshipId = attributeOf(reference, 'r:id') ?? attributeOf(reference, 'id');
    const relationship = (model.preservedWorkbookRelationships ?? []).find(
      (entry) => relationshipId !== undefined && attributeOf(entry.element, 'Id') === relationshipId,
    );
    const part = relationship?.partName;
    if (relationshipId === undefined || part === undefined || !LINK_PART.test(part)) return;
    const xmlBytes = model.preservedParts.get(part);
    const relsBytes = model.preservedParts.get(relationshipsPartOf(part));
    if (xmlBytes === undefined || relsBytes === undefined) return;
    const xml = strFromU8(xmlBytes);
    const rels = strFromU8(relsBytes);
    const link = parseExternalLink(xml, rels);
    if (link === undefined) return;
    link.source = { xml, rels, fingerprint: externalLinkFingerprint(link) };
    lifted.push({ link, part, xml, rels, relationshipId });
  }
  if (new Set(lifted.map((entry) => entry.part)).size !== lifted.length) return;

  const consumed = new Set(lifted.map((entry) => entry.part));
  for (const entry of lifted) {
    model.preservedParts.delete(entry.part);
    model.preservedParts.delete(relationshipsPartOf(entry.part));
    stripContentType(model, entry.part);
  }
  model.preservedWorkbookElements.delete('externalReferences');
  if (model.preservedWorkbookRelationships !== undefined) {
    const kept = model.preservedWorkbookRelationships.filter(
      (entry) => entry.partName === undefined || !consumed.has(entry.partName),
    );
    model.preservedWorkbookRelationships = kept.length === 0 ? undefined : kept;
  }
  model.externalLinks = lifted.map((entry) => entry.link);
}

/**
 * Writes the modelled links directly into an already-decompressed archive map.
 *
 * @param archive Decompressed package, edited in place.
 * @param model Workbook owning the links.
 * @param report Report receiving a degradation when the package already names links of its own.
 * @returns `true` when the archive was modified.
 */
export function applyExternalLinksArchive(
  archive: Record<string, Uint8Array>,
  model: WorkbookModel,
  report?: CompatibilityReport,
): boolean {
  const links = model.externalLinks ?? [];
  if (links.length === 0) return false;
  const workbookPart = archive['xl/workbook.xml'];
  if (workbookPart === undefined) return false;
  let workbookXml = strFromU8(workbookPart);

  // Two lists would be two numberings of `[1]`: refuse rather than guess which wins.
  if (/<(?:\w+:)?externalReferences\b/.test(workbookXml)) {
    if (report !== undefined) reportDegradation(report, 'externalLinks');
    return false;
  }

  let index = nextIndex(Object.keys(archive), LINK_PART);
  const entries: string[] = [];
  for (const link of links) {
    const partName = `xl/externalLinks/externalLink${index}.xml`;
    index += 1;
    const unchanged = link.source !== undefined && link.source.fingerprint === externalLinkFingerprint(link);
    archive[partName] = strToU8(unchanged ? link.source!.xml : serializeExternalLink(link));
    archive[relationshipsPartOf(partName)] = strToU8(unchanged ? link.source!.rels : serializeExternalLinkRelationships(link));
    ensureContentType(archive, partName, CT_EXTERNAL_LINK);
    const id = freeRelationshipId(readRelationships(archive, 'xl/workbook.xml'), 'cfxl');
    addRelationship(archive, 'xl/workbook.xml', { id, type: REL_EXTERNAL_LINK, target: relativeTarget('xl/workbook.xml', partName) });
    entries.push(`<externalReference r:id="${id}"/>`);
  }

  const fragment = `<externalReferences>${entries.join('')}</externalReferences>`;
  // CT_Workbook: ... sheets, functionGroups, externalReferences, definedNames ...
  const anchor = findElement(workbookXml, 'functionGroups') ?? findElement(workbookXml, 'sheets');
  if (anchor === undefined) {
    if (report !== undefined) reportDegradation(report, 'externalLinks');
    return false;
  }
  workbookXml = workbookXml.slice(0, anchor.end) + fragment + workbookXml.slice(anchor.end);
  if (!/<(?:\w+:)?workbook\b[^>]*\bxmlns:r=/.test(workbookXml)) {
    workbookXml = workbookXml.replace(/<(\w+:)?workbook\b/, `<$1workbook xmlns:r="${NS_R}"`);
  }
  archive['xl/workbook.xml'] = strToU8(workbookXml);
  return true;
}

/**
 * Writes the modelled links into a package after the hybrid patches.
 *
 * @param bytes Package produced by the hybrid writer.
 * @param model Workbook owning the links.
 * @param report Report receiving a degradation when the package already names links of its own.
 * @returns The package with the link parts attached.
 */
export function applyExternalLinks(bytes: Uint8Array, model: WorkbookModel, report?: CompatibilityReport): Uint8Array {
  if (!workbookHasExternalLinks(model)) return bytes;
  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    if (report !== undefined) reportDegradation(report, 'externalLinks');
    return bytes;
  }
  return applyExternalLinksArchive(archive, model, report) ? zipSync(archive, { level: 6 }) : bytes;
}
