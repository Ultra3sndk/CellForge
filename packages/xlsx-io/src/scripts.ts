/**
 * Saved automation scripts in the OOXML package.
 *
 * Stored alongside saved queries as a dedicated custom XML part under a
 * CellForge namespace (`urn:cellforge:scripts:1`) so Excel and LibreOffice
 * ignore and preserve them verbatim while CellForge round-trips them faithfully:
 *
 *     customXml/itemN.xml            <cellforgeScripts xmlns="urn:cellforge:scripts:1">JSON</cellforgeScripts>
 *     customXml/itemPropsN.xml       the datastore item naming that namespace
 *     customXml/_rels/itemN.xml.rels the item's link to its properties
 *     xl/_rels/workbook.xml.rels     the workbook's link to the item
 *
 * Fidelity rule: only parts carrying `SCRIPTS_NAMESPACE` whose JSON validates
 * cleanly via `validateScript` are lifted into `WorkbookModel.scripts`; foreign
 * `customXml` parts remain untouched in `preservedParts`.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';
import { validateScript, type AutomationScriptModel, type WorkbookModel } from '@cellforge/model';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  NS_REL,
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
} from './package-parts.js';
import { assertXmlBudget, attributeOf, decodeText, findElement } from './xml-text.js';

/** Namespace of the automation scripts part. */
export const SCRIPTS_NAMESPACE = 'urn:cellforge:scripts:1';

const REL_CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml';
const REL_CUSTOM_XML_PROPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps';
const CT_CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml';
const NS_CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const ITEM_PART = /^customXml\/item(\d+)\.xml$/;
const ITEM_PROPS_PART = /^customXml\/itemProps(\d+)\.xml$/;
const ITEM_ID = '{43656C6C-466F-7267-6500-000000000003}';
const ROOT = 'cellforgeScripts';

/**
 * Reports whether the workbook holds at least one automation script.
 *
 * @param model Workbook to inspect.
 * @returns `true` when scripts are modelled.
 */
export function workbookHasScripts(model: WorkbookModel): boolean {
  return (model.scripts?.length ?? 0) > 0;
}

/**
 * Serializes the scripts part.
 *
 * @param scripts Scripts to write.
 * @returns The `itemN.xml` content.
 */
export function serializeScripts(scripts: readonly AutomationScriptModel[]): string {
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<${ROOT} xmlns="${SCRIPTS_NAMESPACE}" version="1">${escapeBody(JSON.stringify(scripts))}</${ROOT}>`
  );
}

/**
 * Parses a CellForge scripts custom XML part.
 *
 * @param xml The `itemN.xml` content.
 * @returns Validated scripts, or `undefined` if not ours or malformed.
 */
export function parseScripts(xml: string): AutomationScriptModel[] | undefined {
  assertXmlBudget(xml, 'scripts');
  const element = findElement(xml, ROOT);
  if (element === undefined) return undefined;
  const namespace = attributeOf(element.attributes, 'xmlns');
  if (namespace !== SCRIPTS_NAMESPACE) return undefined;
  let value: unknown;
  try {
    value = JSON.parse(decodeText(element.body));
  } catch {
    return undefined;
  }
  if (!Array.isArray(value) || value.length === 0) return undefined;
  const scripts = value as AutomationScriptModel[];
  const ids = new Set<string>();
  const names = new Set<string>();
  try {
    for (const script of scripts) {
      if (typeof script !== 'object' || script === null || typeof script.id !== 'string' || typeof script.name !== 'string') {
        return undefined;
      }
      if (validateScript(script).length > 0) return undefined;
      const idKey = script.id.toLowerCase();
      const nameKey = script.name.trim().toLocaleLowerCase();
      if (ids.has(idKey) || names.has(nameKey)) return undefined;
      ids.add(idKey);
      names.add(nameKey);
    }
  } catch {
    return undefined;
  }
  return scripts;
}

/**
 * Lifts CellForge automation scripts out of carried parts into `model.scripts`.
 *
 * @param model Workbook built from a file.
 */
export function extractScripts(model: WorkbookModel): void {
  const relationships = model.preservedWorkbookRelationships ?? [];
  const lifted: AutomationScriptModel[] = [];
  const seenIds = new Set<string>();
  const seenNames = new Set<string>();
  const consumedEntries = new Set<(typeof relationships)[number]>();

  for (const entry of relationships) {
    const part = entry.partName;
    if (entry.external || part === undefined || !ITEM_PART.test(part)) continue;
    if (attributeOf(entry.element, 'Type') !== REL_CUSTOM_XML) continue;
    const bytes = model.preservedParts.get(part);
    if (bytes === undefined) continue;
    const scripts = parseScripts(strFromU8(bytes));
    if (scripts === undefined) continue;
    if (
      scripts.some(
        (script) => seenIds.has(script.id.toLowerCase()) || seenNames.has(script.name.trim().toLocaleLowerCase()),
      )
    ) {
      continue;
    }

    for (const script of scripts) {
      seenIds.add(script.id.toLowerCase());
      seenNames.add(script.name.trim().toLocaleLowerCase());
      lifted.push(script);
    }
    consumedEntries.add(entry);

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
  model.scripts = lifted;
}

/**
 * Writes the modelled automation scripts into an already-decompressed archive.
 *
 * @param archive Decompressed package, edited in place.
 * @param model Workbook owning the scripts.
 * @returns `true` when the archive was modified.
 */
export function applyScriptsArchive(archive: Record<string, Uint8Array>, model: WorkbookModel): boolean {
  const scripts = model.scripts ?? [];
  if (scripts.length === 0) return false;
  if (archive['xl/workbook.xml'] === undefined || archive['[Content_Types].xml'] === undefined) {
    return false;
  }

  const knownNames = [...Object.keys(archive), ...model.preservedParts.keys()];
  const index = Math.max(nextIndex(knownNames, ITEM_PART), nextIndex(knownNames, ITEM_PROPS_PART));
  const item = `customXml/item${index}.xml`;
  const props = `customXml/itemProps${index}.xml`;

  archive[item] = strToU8(serializeScripts(scripts));
  archive[props] = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<ds:datastoreItem ds:itemID="${ITEM_ID}" xmlns:ds="${NS_CUSTOM_XML}">` +
      `<ds:schemaRefs><ds:schemaRef ds:uri="${SCRIPTS_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`,
  );
  archive[relationshipsPartOf(item)] = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${REL_CUSTOM_XML_PROPS}" Target="${relativeTarget(item, props)}"/></Relationships>`,
  );
  ensureDefaultContentType(archive, 'xml', 'application/xml');
  ensureContentType(archive, props, CT_CUSTOM_XML_PROPS);

  const id = freeRelationshipId(readRelationships(archive, 'xl/workbook.xml'), 'cfs');
  addRelationship(archive, 'xl/workbook.xml', {
    id,
    type: REL_CUSTOM_XML,
    target: relativeTarget('xl/workbook.xml', item),
  });
  return true;
}

/**
 * Standalone helper writing modelled scripts into a serialized `.xlsx` byte buffer.
 *
 * @param bytes Package bytes.
 * @param model Workbook owning the scripts.
 * @returns Updated package bytes.
 */
export function applyScripts(bytes: Uint8Array, model: WorkbookModel): Uint8Array {
  if (!workbookHasScripts(model)) return bytes;
  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    return bytes;
  }
  return applyScriptsArchive(archive, model) ? zipSync(archive, { level: 6 }) : bytes;
}
