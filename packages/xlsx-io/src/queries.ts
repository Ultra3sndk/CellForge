/**
 * Saved imports in the package.
 *
 * Excel keeps Power Query in `customXml/item1.xml` as a binary `DataMashup`
 * blob of M code, which this application neither reads nor writes: those parts
 * stay carried, untouched. The queries made here are stored beside them as a
 * custom XML part of their own — the extension point the format provides for
 * exactly this — under a namespace Excel has no reason to look at:
 *
 *     customXml/itemN.xml            <cellforgeQueries xmlns="urn:cellforge:queries:1">JSON</cellforgeQueries>
 *     customXml/itemPropsN.xml       the datastore item naming that namespace
 *     customXml/_rels/itemN.xml.rels the item's link to its properties
 *     xl/_rels/workbook.xml.rels     the workbook's link to the item
 *
 * The definition is JSON inside the element: a query is plain data, and a
 * single text node means the part reads back exactly what it was given.
 *
 * Fidelity rule: a part is lifted into the model only when it carries this
 * namespace and every query in it is a well-formed definition; anything else
 * stays a carried part.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';
import { validateQuery, type QueryModel, type WorkbookModel } from '@cellforge/model';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  addRelationship,
  ensureContentType,
  ensureDefaultContentType,
  escapeBody,
  freeRelationshipId,
  nextIndex,
  readRelationships,
  relationshipsPartOf,
  relativeTarget,
  stripContentType,
  NS_REL,
} from './package-parts.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import { assertXmlBudget, attributeOf, decodeText, findElement } from './xml-text.js';

/** Namespace of the part; the number changes only if the content stops reading back. */
export const QUERIES_NAMESPACE = 'urn:cellforge:queries:1';

const REL_CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml';
const REL_CUSTOM_XML_PROPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps';
const CT_CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml';
const NS_CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const ITEM_PART = /^customXml\/item(\d+)\.xml$/;
const ITEM_PROPS_PART = /^customXml\/itemProps(\d+)\.xml$/;
const ITEM_ID = '{43656C6C-466F-7267-6500-000000000002}';
const ROOT = 'cellforgeQueries';

/**
 * Reports whether the workbook holds at least one saved query.
 *
 * @param model Workbook to inspect.
 * @returns `true` when queries are modelled.
 */
export function workbookHasQueries(model: WorkbookModel): boolean {
  return (model.queries?.length ?? 0) > 0;
}

/**
 * Serializes the queries part.
 *
 * @param queries Queries to write.
 * @returns The `itemN.xml` content.
 */
export function serializeQueries(queries: readonly QueryModel[]): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<${ROOT} xmlns="${QUERIES_NAMESPACE}" version="1">${escapeBody(JSON.stringify(queries))}</${ROOT}>`
  );
}

/**
 * Reads the queries part.
 *
 * @param xml The `itemN.xml` content.
 * @returns The queries, or `undefined` when the part is not ours or any definition is unusable.
 */
export function parseQueries(xml: string): QueryModel[] | undefined {
  assertXmlBudget(xml, 'queries');
  const element = findElement(xml, ROOT);
  if (element === undefined) return undefined;
  const namespace = attributeOf(element.attributes, 'xmlns');
  if (namespace !== QUERIES_NAMESPACE) return undefined;
  let value: unknown;
  try {
    value = JSON.parse(decodeText(element.body));
  } catch {
    return undefined;
  }
  if (!Array.isArray(value) || value.length === 0) return undefined;
  const queries = value as QueryModel[];
  const names = new Set<string>();
  try {
    for (const query of queries) {
      if (typeof query !== 'object' || query === null || typeof query.name !== 'string') return undefined;
      if (validateQuery(query).length > 0) return undefined;
      const key = query.name.toLocaleLowerCase();
      if (names.has(key)) return undefined;
      names.add(key);
    }
  } catch {
    return undefined;
  }
  return queries;
}

/**
 * Lifts the queries part(s) out of the carried parts and into the model.
 *
 * @param model Workbook built from a file.
 */
export function extractQueries(model: WorkbookModel): void {
  const relationships = model.preservedWorkbookRelationships ?? [];
  const lifted: QueryModel[] = [];
  const seenNames = new Set<string>();
  const consumedEntries = new Set<(typeof relationships)[number]>();

  for (const entry of relationships) {
    const part = entry.partName;
    if (entry.external || part === undefined || !ITEM_PART.test(part)) continue;
    if (attributeOf(entry.element, 'Type') !== REL_CUSTOM_XML) continue;
    const bytes = model.preservedParts.get(part);
    if (bytes === undefined) continue;
    const queries = parseQueries(strFromU8(bytes));
    if (queries === undefined) continue;
    if (queries.some((query) => seenNames.has(query.name.toLocaleLowerCase()))) continue;

    for (const query of queries) {
      seenNames.add(query.name.toLocaleLowerCase());
      lifted.push(query);
    }
    consumedEntries.add(entry);

    // The item's own relationships point at its properties part: both go with it.
    const relsName = relationshipsPartOf(part);
    const relsBytes = model.preservedParts.get(relsName);
    if (relsBytes !== undefined) {
      const archive: Record<string, Uint8Array> = { [relsName]: relsBytes };
      for (const relationship of readRelationships(archive, part)) {
        if (relationship.part === undefined || relationship.type !== REL_CUSTOM_XML_PROPS) continue;
        if (model.preservedParts.delete(relationship.part)) stripContentType(model, relationship.part);
      }
    }
    if (model.preservedParts.delete(part)) stripContentType(model, part);
    model.preservedParts.delete(relsName);
  }

  if (consumedEntries.size === 0) return;
  const kept = relationships.filter((candidate) => !consumedEntries.has(candidate));
  model.preservedWorkbookRelationships = kept.length === 0 ? undefined : kept;
  model.queries = lifted;
}

/**
 * Writes the modelled queries directly into an already-decompressed archive map.
 *
 * @param archive Decompressed package, edited in place.
 * @param model Workbook owning the queries.
 * @param report Report receiving a degradation when the queries cannot be attached.
 * @returns `true` when the archive was modified.
 */
export function applyQueriesArchive(
  archive: Record<string, Uint8Array>,
  model: WorkbookModel,
  report?: CompatibilityReport,
): boolean {
  const queries = model.queries ?? [];
  if (queries.length === 0) return false;
  if (archive['xl/workbook.xml'] === undefined || archive['[Content_Types].xml'] === undefined) {
    if (report !== undefined) reportDegradation(report, 'queries');
    return false;
  }

  const knownNames = [...Object.keys(archive), ...model.preservedParts.keys()];
  const index = Math.max(nextIndex(knownNames, ITEM_PART), nextIndex(knownNames, ITEM_PROPS_PART));
  const item = `customXml/item${index}.xml`;
  const props = `customXml/itemProps${index}.xml`;

  archive[item] = strToU8(serializeQueries(queries));
  archive[props] = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<ds:datastoreItem ds:itemID="${ITEM_ID}" xmlns:ds="${NS_CUSTOM_XML}">` +
      `<ds:schemaRefs><ds:schemaRef ds:uri="${QUERIES_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`,
  );
  archive[relationshipsPartOf(item)] = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${REL_CUSTOM_XML_PROPS}" Target="${relativeTarget(item, props)}"/></Relationships>`,
  );
  ensureDefaultContentType(archive, 'xml', 'application/xml');
  ensureContentType(archive, props, CT_CUSTOM_XML_PROPS);

  const id = freeRelationshipId(readRelationships(archive, 'xl/workbook.xml'), 'cfq');
  addRelationship(archive, 'xl/workbook.xml', { id, type: REL_CUSTOM_XML, target: relativeTarget('xl/workbook.xml', item) });
  return true;
}

/**
 * Writes the modelled queries into a package after the hybrid patches.
 *
 * @param bytes Package produced by the hybrid writer.
 * @param model Workbook owning the queries.
 * @param report Report receiving a degradation when the queries cannot be attached.
 * @returns The package with the queries part attached.
 */
export function applyQueries(bytes: Uint8Array, model: WorkbookModel, report?: CompatibilityReport): Uint8Array {
  if (!workbookHasQueries(model)) return bytes;
  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    if (report !== undefined) reportDegradation(report, 'queries');
    return bytes;
  }
  return applyQueriesArchive(archive, model, report) ? zipSync(archive, { level: 6 }) : bytes;
}
