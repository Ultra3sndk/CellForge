/**
 * Saved pivot table slicers (`SheetModel.slicers`) in the OOXML package.
 *
 * Persisted as a dedicated CellForge `customXml` part (`urn:cellforge:slicers:1`)
 * alongside saved queries and automation scripts so Excel, LibreOffice, and
 * openpyxl open the workbook cleanly without repair dialogs while CellForge
 * preserves slicer cards, positions, and active selections across round-trips.
 */

import { strFromU8, strToU8 } from 'fflate';
import type { SlicerModel, WorkbookModel } from '@cellforge/model';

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

/** Namespace of the slicers custom XML part. */
export const SLICERS_NAMESPACE = 'urn:cellforge:slicers:1';

const REL_CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml';
const REL_CUSTOM_XML_PROPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps';
const CT_CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml';
const NS_CUSTOM_XML = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const ITEM_PART = /^customXml\/item(\d+)\.xml$/;
const ITEM_PROPS_PART = /^customXml\/itemProps(\d+)\.xml$/;
const ITEM_ID = '{43656C6C-466F-7267-6500-000000000004}';
const ROOT = 'cellforgeSlicers';

interface PersistedSlicerRecord {
  sheetName: string;
  pivotName?: string;
  slicer: SlicerModel;
}

/** Reports whether any sheet in `model` carries modelled slicers. */
export function workbookHasSlicers(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.slicers?.length ?? 0) > 0);
}

/** Serializes all slicers in `model` into the `customXml` payload. */
export function serializeSlicers(model: WorkbookModel): string {
  const pivotNameById = new Map<string, string>();
  for (const sheet of model.sheets) {
    for (const pivot of sheet.pivots ?? []) pivotNameById.set(pivot.id, pivot.name);
  }
  const records: PersistedSlicerRecord[] = [];
  for (const sheet of model.sheets) {
    for (const slicer of sheet.slicers ?? []) {
      const pivotName = pivotNameById.get(slicer.pivotId);
      records.push({
        sheetName: sheet.name,
        ...(pivotName === undefined ? {} : { pivotName }),
        slicer,
      });
    }
  }
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    `<${ROOT} xmlns="${SLICERS_NAMESPACE}" version="1">${escapeBody(JSON.stringify(records))}</${ROOT}>`
  );
}

/** Parses a CellForge slicers custom XML part. */
export function parseSlicers(xml: string): PersistedSlicerRecord[] | undefined {
  assertXmlBudget(xml, 'slicers');
  const element = findElement(xml, ROOT);
  if (element === undefined) return undefined;
  if (attributeOf(element.attributes, 'xmlns') !== SLICERS_NAMESPACE) return undefined;
  let raw: unknown;
  try {
    raw = JSON.parse(decodeText(element.body));
  } catch {
    return undefined;
  }
  if (!Array.isArray(raw) || raw.length === 0) return undefined;
  const out: PersistedSlicerRecord[] = [];
  for (const item of raw) {
    if (typeof item !== 'object' || item === null) return undefined;
    const rec = item as Partial<PersistedSlicerRecord>;
    if (typeof rec.sheetName !== 'string' || typeof rec.slicer !== 'object' || rec.slicer === null) return undefined;
    const s = rec.slicer as Partial<SlicerModel>;
    if (
      typeof s.id !== 'string' ||
      typeof s.name !== 'string' ||
      typeof s.pivotId !== 'string' ||
      typeof s.field !== 'string' ||
      typeof s.anchor !== 'object' ||
      s.anchor === null
    ) {
      return undefined;
    }
    out.push({
      sheetName: rec.sheetName,
      ...(typeof rec.pivotName === 'string' ? { pivotName: rec.pivotName } : {}),
      slicer: {
        id: s.id,
        name: s.name,
        pivotId: s.pivotId,
        field: s.field,
        ...(Array.isArray(s.selectedValues) && s.selectedValues.length > 0
          ? { selectedValues: s.selectedValues.map(String) }
          : {}),
        anchor: {
          col: Number(s.anchor.col) || 0,
          row: Number(s.anchor.row) || 0,
          widthPx: Math.max(140, Number(s.anchor.widthPx) || 190),
          heightPx: Math.max(110, Number(s.anchor.heightPx) || 210),
        },
        ...(typeof s.columns === 'number' && s.columns > 1 ? { columns: Math.round(s.columns) } : {}),
      },
    });
  }
  return out;
}

/**
 * Lifts CellForge slicers out of `customXml` parts into `SheetModel.slicers`
 * and re-binds each slicer's `pivotId` to the reloaded pivot with the same name.
 */
export function extractSlicers(model: WorkbookModel): void {
  const relationships = model.preservedWorkbookRelationships ?? [];
  const consumed = new Set<(typeof relationships)[number]>();
  const allRecords: PersistedSlicerRecord[] = [];

  for (const entry of relationships) {
    const part = entry.partName;
    if (entry.external || part === undefined || !ITEM_PART.test(part)) continue;
    if (attributeOf(entry.element, 'Type') !== REL_CUSTOM_XML) continue;
    const bytes = model.preservedParts.get(part);
    if (bytes === undefined) continue;
    const parsed = parseSlicers(strFromU8(bytes));
    if (parsed === undefined) continue;
    allRecords.push(...parsed);
    consumed.add(entry);

    const relsName = relationshipsPartOf(part);
    const relsBytes = model.preservedParts.get(relsName);
    if (relsBytes !== undefined) {
      const archive: Record<string, Uint8Array> = { [relsName]: relsBytes };
      for (const rel of readRelationships(archive, part)) {
        if (rel.part !== undefined && rel.type === REL_CUSTOM_XML_PROPS) {
          if (model.preservedParts.delete(rel.part)) stripContentType(model, rel.part);
        }
      }
    }
    if (model.preservedParts.delete(part)) stripContentType(model, part);
    model.preservedParts.delete(relsName);
  }

  if (consumed.size === 0) return;
  const kept = relationships.filter((entry) => !consumed.has(entry));
  model.preservedWorkbookRelationships = kept.length === 0 ? undefined : kept;

  const pivotIdByName = new Map<string, string>();
  for (const sheet of model.sheets) {
    for (const pivot of sheet.pivots ?? []) {
      pivotIdByName.set(pivot.name.toLocaleLowerCase(), pivot.id);
    }
  }

  for (const record of allRecords) {
    const targetSheet = model.sheets.find(
      (sheet) => sheet.name.toLocaleLowerCase() === record.sheetName.toLocaleLowerCase(),
    );
    if (targetSheet === undefined) continue;
    const reboundPivotId =
      record.pivotName !== undefined
        ? (pivotIdByName.get(record.pivotName.toLocaleLowerCase()) ?? record.slicer.pivotId)
        : record.slicer.pivotId;
    const slicer: SlicerModel = { ...record.slicer, pivotId: reboundPivotId };
    targetSheet.slicers = [...(targetSheet.slicers ?? []), slicer];
  }
}

/** Writes modelled slicers into an already-decompressed archive. */
export function applySlicersArchive(archive: Record<string, Uint8Array>, model: WorkbookModel): boolean {
  if (!workbookHasSlicers(model)) return false;
  if (archive['xl/workbook.xml'] === undefined || archive['[Content_Types].xml'] === undefined) return false;

  const knownNames = [...Object.keys(archive), ...model.preservedParts.keys()];
  const index = Math.max(nextIndex(knownNames, ITEM_PART), nextIndex(knownNames, ITEM_PROPS_PART));
  const item = `customXml/item${index}.xml`;
  const props = `customXml/itemProps${index}.xml`;

  archive[item] = strToU8(serializeSlicers(model));
  archive[props] = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<ds:datastoreItem ds:itemID="${ITEM_ID}" xmlns:ds="${NS_CUSTOM_XML}">` +
      `<ds:schemaRefs><ds:schemaRef ds:uri="${SLICERS_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`,
  );
  archive[relationshipsPartOf(item)] = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="${REL_CUSTOM_XML_PROPS}" Target="${relativeTarget(item, props)}"/></Relationships>`,
  );
  ensureDefaultContentType(archive, 'xml', 'application/xml');
  ensureContentType(archive, props, CT_CUSTOM_XML_PROPS);

  const id = freeRelationshipId(readRelationships(archive, 'xl/workbook.xml'), 'cfsl');
  addRelationship(archive, 'xl/workbook.xml', {
    id,
    type: REL_CUSTOM_XML,
    target: relativeTarget('xl/workbook.xml', item),
  });
  return true;
}
