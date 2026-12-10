/**
 * Pivot tables: read from a package into the model, write back as real Excel
 * pivotTable / pivotCache parts that openpyxl, LibreOffice, and Excel can open.
 *
 * Editable pivots are regenerated from {@link PivotTableModel}. Imported tables
 * keep their parts verbatim on the model and are rewritten byte for byte.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';

import {
  columnIndexToName,
  nextPivotId,
  parsePivotSourceRange,
  pivotFieldNames,
  resolvePivotSourceSheet,
  toCellKey,
  type PivotAggregation,
  type PivotCalculatedFieldModel,
  type PivotDataFieldModel,
  type PivotTableModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import {
  NS_MAIN,
  NS_R,
  NS_REL,
  addRelationship,
  ensureContentType,
  escapeAttr,
  freeRelationshipId,
  readRelationships,
  relationshipsPartOf,
  relativeTarget,
  resolveTarget,
  sheetPartPaths,
  stripContentType,
} from './package-parts.js';
import { reportDegradation, type CompatibilityReport } from './report.js';
import {
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  findElement,
  withAttribute,
} from './xml-text.js';

const REL_PIVOT_TABLE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable';
const REL_PIVOT_CACHE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition';
const REL_PIVOT_RECORDS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords';
const CT_PIVOT_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';
const CT_PIVOT_CACHE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
const CT_PIVOT_RECORDS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml';

/** Child sequence of `CT_Workbook` for schema-valid `<pivotCaches>` insertion. */
const WORKBOOK_ORDER = [
  'fileVersion',
  'fileSharing',
  'workbookPr',
  'workbookProtection',
  'bookViews',
  'sheets',
  'functionGroups',
  'externalReferences',
  'definedNames',
  'calcPr',
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
];

const AGG_TO_OOXML: Record<PivotAggregation, string> = {
  sum: 'sum',
  count: 'count',
  average: 'average',
  max: 'max',
  min: 'min',
  product: 'product',
  countNums: 'countNums',
  stdDev: 'stdDev',
  stdDevp: 'stdDevp',
  var: 'var',
  varp: 'varp',
};

const OOXML_TO_AGG: Record<string, PivotAggregation> = {
  sum: 'sum',
  count: 'count',
  average: 'average',
  max: 'max',
  min: 'min',
  product: 'product',
  countNums: 'countNums',
  stdDev: 'stdDev',
  stdDevp: 'stdDevp',
  var: 'var',
  varp: 'varp',
};

/**
 * Lifts pivot tables written by CellForge out of preserved archive parts into
 * {@link SheetModel.pivots}.
 *
 * Foreign Excel-authored pivots remain untouched in `preservedParts` and their
 * workbook/sheet relationships remain intact.
 *
 * @param model Workbook built from a file.
 */
export function extractPivots(model: WorkbookModel): void {
  type CacheEntry = { definition: string; records?: string; defPart: string; recordsPart?: string; relId: string };
  const cacheById = new Map<number, CacheEntry>();

  const cacheElements = model.preservedWorkbookElements.get('pivotCaches') ?? [];
  for (const element of cacheElements) {
    for (const cache of childElements(element, 'pivotCache')) {
      const cacheId = Number(attributeOf(cache, 'cacheId') ?? '');
      const relId = attributeOf(cache, 'r:id') ?? attributeOf(cache, 'id');
      if (!Number.isFinite(cacheId) || relId === undefined) continue;
      const rel = (model.preservedWorkbookRelationships ?? []).find(
        (entry) => attributeOf(entry.element, 'Id') === relId,
      );
      if (rel?.partName === undefined) continue;
      const definitionBytes = model.preservedParts.get(rel.partName);
      if (definitionBytes === undefined) continue;
      const definition = strFromU8(definitionBytes);
      const recordsPart = resolveCacheRecordsPart(model, rel.partName);
      const recordsBytes = recordsPart === undefined ? undefined : model.preservedParts.get(recordsPart);
      const records = recordsBytes === undefined ? undefined : strFromU8(recordsBytes);
      cacheById.set(cacheId, {
        definition,
        ...(records === undefined ? {} : { records }),
        defPart: rel.partName,
        ...(recordsPart === undefined ? {} : { recordsPart }),
        relId,
      });
    }
  }

  const consumedCacheIds = new Set<number>();
  let liftedAny = false;

  for (const sheet of model.sheets) {
    const pivots: PivotTableModel[] = [];
    const keptRels: typeof sheet.preservedRelationships = [];
    for (const entry of sheet.preservedRelationships ?? []) {
      if (entry.partName === undefined || !/\/pivotTables\/pivotTable\d+\.xml$/.test(entry.partName)) {
        keptRels.push(entry);
        continue;
      }
      const bytes = model.preservedParts.get(entry.partName);
      if (bytes === undefined) {
        keptRels.push(entry);
        continue;
      }
      const xml = strFromU8(bytes);
      const root = findElement(xml, 'pivotTableDefinition');
      if (root === undefined) {
        keptRels.push(entry);
        continue;
      }
      // Only caches stamped with `refreshedBy="CellForge"` are lifted into the model;
      // Excel-authored pivots stay untouched on the hybrid preserved path.
      const cacheId = Number(attributeOf(`<x ${root.attributes}>`, 'cacheId') ?? '0');
      const cache = cacheById.get(cacheId);
      if (cache?.definition.includes('refreshedBy="CellForge"') !== true) {
        keptRels.push(entry);
        continue;
      }
      const pivot = parsePivotDefinition(xml, cache);
      pivots.push(pivot);
      liftedAny = true;
      model.preservedParts.delete(entry.partName);
      model.preservedParts.delete(relationshipsPartOf(entry.partName));
      stripContentType(model, entry.partName);
      if (cache !== undefined) {
        model.preservedParts.delete(cache.defPart);
        stripContentType(model, cache.defPart);
        model.preservedParts.delete(relationshipsPartOf(cache.defPart));
        if (cache.recordsPart !== undefined) {
          model.preservedParts.delete(cache.recordsPart);
          stripContentType(model, cache.recordsPart);
        }
        consumedCacheIds.add(cacheId);
      }
    }
    if (pivots.length > 0) {
      sheet.pivots = [...(sheet.pivots ?? []), ...pivots];
      sheet.preservedElements.delete('pivotTables');
    }
    sheet.preservedRelationships = keptRels.length === 0 ? undefined : keptRels;
  }

  if (!liftedAny) return;

  if (consumedCacheIds.size > 0) {
    const remaining: string[] = [];
    for (const [cacheId, cache] of cacheById) {
      if (consumedCacheIds.has(cacheId)) continue;
      remaining.push(`<pivotCache cacheId="${cacheId}" r:id="${cache.relId}"/>`);
    }
    if (remaining.length === 0) model.preservedWorkbookElements.delete('pivotCaches');
    else model.preservedWorkbookElements.set('pivotCaches', [`<pivotCaches>${remaining.join('')}</pivotCaches>`]);

    if (model.preservedWorkbookRelationships !== undefined) {
      const consumedParts = new Set(
        [...consumedCacheIds]
          .map((id) => cacheById.get(id)?.defPart)
          .filter((part): part is string => part !== undefined),
      );
      model.preservedWorkbookRelationships = model.preservedWorkbookRelationships.filter(
        (entry) => entry.partName === undefined || !consumedParts.has(entry.partName),
      );
      if (model.preservedWorkbookRelationships.length === 0) {
        model.preservedWorkbookRelationships = undefined;
      }
    }
  }
}

/**
 * Applies modelled pivot tables directly onto an already-decompressed archive map.
 *
 * Preserves any existing foreign Excel `<pivotCache>` entries and relationships
 * without deleting or colliding with them, creates the required ECMA-376
 * `xl/pivotTables/_rels/pivotTableN.xml.rels` relationship to each table's cache,
 * and never injects an invalid `<pivotTables>` element into worksheet XML.
 *
 * @param archive Package entries, edited in place.
 * @param model Workbook owning the pivots.
 * @returns `true` when at least one pivot table was written.
 */
export function applyPivotsArchive(
  archive: Record<string, Uint8Array>,
  model: WorkbookModel,
): boolean {
  if (!workbookHasPivots(model)) return false;

  const partPaths = sheetPartPaths(archive);
  let tableIndex = nextPartIndex(archive, model, /^xl\/pivotTables\/pivotTable(\d+)\.xml$/);
  let cacheIndex = Math.max(
    nextPartIndex(archive, model, /^xl\/pivotCache\/pivotCacheDefinition(\d+)\.xml$/),
    nextPartIndex(archive, model, /^xl\/pivotCache\/pivotCacheRecords(\d+)\.xml$/),
  );

  const allPivots: { sheetIndex: number; pivot: PivotTableModel }[] = [];
  model.sheets.forEach((sheet, sheetIndex) => {
    for (const pivot of sheet.pivots ?? []) allPivots.push({ sheetIndex, pivot });
  });

  // Collect cacheIds already declared by preserved Excel pivots in `xl/workbook.xml`.
  const workbookPart = archive['xl/workbook.xml'];
  const existingWorkbookXml = workbookPart === undefined ? '' : strFromU8(workbookPart);
  const existingCacheIds = new Set<number>();
  let maxCacheId = 0;
  for (const el of childElements(findElement(existingWorkbookXml, 'pivotCaches')?.body ?? '', 'pivotCache')) {
    const id = Number(attributeOf(el, 'cacheId'));
    if (Number.isFinite(id)) {
      existingCacheIds.add(id);
      if (id > maxCacheId) maxCacheId = id;
    }
  }
  const cacheIdMap = new Map<number, number>();
  const resolvedCacheId = (original: number): number => {
    const mapped = cacheIdMap.get(original);
    if (mapped !== undefined) return mapped;
    let next = Number.isInteger(original) && original >= 0 ? original : maxCacheId + 1;
    if (existingCacheIds.has(next)) {
      next = maxCacheId + 1;
    }
    existingCacheIds.add(next);
    if (next > maxCacheId) maxCacheId = next;
    cacheIdMap.set(original, next);
    return next;
  };

  const workbookRels = readRelationships(archive, 'xl/workbook.xml');
  const cacheParts = new Map<number, { writtenCacheId: number; defPart: string; recordsPart: string; relId: string }>();

  // Emit one cache part per modelled cacheId.
  for (const { sheetIndex, pivot } of allPivots) {
    if (cacheParts.has(pivot.cacheId)) continue;
    const sheet = model.sheets[sheetIndex]!;
    const defPart = `xl/pivotCache/pivotCacheDefinition${cacheIndex}.xml`;
    const recordsPart = `xl/pivotCache/pivotCacheRecords${cacheIndex}.xml`;
    const relId = freeRelationshipId(workbookRels, 'cfpv');
    workbookRels.push({ id: relId, type: REL_PIVOT_CACHE, target: '', part: defPart, element: '' });
    cacheIndex += 1;

    const writtenCacheId = resolvedCacheId(pivot.cacheId);
    // Editable pivots are always regenerated from the model so edits survive save/reload.
    // Raw cache XML is used only for non-editable pivots (`editable === false`).
    const useRawCache =
      !pivot.editable &&
      pivot.rawCacheDefinitionXml !== undefined &&
      pivot.rawCacheRecordsXml !== undefined;
    if (useRawCache) {
      let defXml = pivot.rawCacheDefinitionXml!;
      const openEnd = defXml.indexOf('>');
      const openTag = openEnd < 0 ? defXml : defXml.slice(0, openEnd + 1);
      if (!/\bxmlns:r\s*=/.test(openTag)) {
        defXml = defXml.replace(/<((?:\w+:)?pivotCacheDefinition)\b/, `<$1 xmlns:r="${NS_R}"`);
      }
      defXml = withAttribute(defXml, 'r:id', 'rId1');
      archive[defPart] = strToU8(defXml);
      archive[recordsPart] = strToU8(pivot.rawCacheRecordsXml!);
    } else {
      const built = buildCacheParts(model, sheet, pivot);
      archive[defPart] = strToU8(built.definition);
      archive[recordsPart] = strToU8(built.records);
    }

    const recordsFile = recordsPart.slice(recordsPart.lastIndexOf('/') + 1);
    archive[relationshipsPartOf(defPart)] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="${NS_REL}">` +
        `<Relationship Id="rId1" Type="${REL_PIVOT_RECORDS}" Target="${escapeAttr(recordsFile)}"/>` +
        `</Relationships>`,
    );
    ensureContentType(archive, defPart, CT_PIVOT_CACHE);
    ensureContentType(archive, recordsPart, CT_PIVOT_RECORDS);
    cacheParts.set(pivot.cacheId, { writtenCacheId, defPart, recordsPart, relId });
  }

  // Append new workbook pivotCache relationships (preserving any foreign Excel pivot caches).
  const newCacheElements: string[] = [];
  for (const parts of cacheParts.values()) {
    const target = parts.defPart.replace(/^xl\//, '');
    addRelationship(archive, 'xl/workbook.xml', {
      id: parts.relId,
      type: REL_PIVOT_CACHE,
      target,
    });
    newCacheElements.push(`<pivotCache cacheId="${parts.writtenCacheId}" r:id="${parts.relId}"/>`);
  }

  if (workbookPart !== undefined && newCacheElements.length > 0) {
    let workbookXml = strFromU8(workbookPart);
    const rootMatch = /<((?:\w+:)?workbook)\b([^>]*)>/.exec(workbookXml);
    if (rootMatch !== null && !/\bxmlns:r\s*=/.test(rootMatch[2] ?? '')) {
      const at = rootMatch.index + `<${rootMatch[1]!}`.length;
      workbookXml = `${workbookXml.slice(0, at)} xmlns:r="${NS_R}"${workbookXml.slice(at)}`;
    }
    const existingPivotCaches = directChildren(workbookXml).find((child) => child.name === 'pivotCaches');
    if (existingPivotCaches !== undefined) {
      const block = workbookXml.slice(existingPivotCaches.start, existingPivotCaches.end);
      const closeAt = block.lastIndexOf('</');
      const merged =
        closeAt >= 0
          ? `${block.slice(0, closeAt)}${newCacheElements.join('')}${block.slice(closeAt)}`
          : `<pivotCaches>${newCacheElements.join('')}</pivotCaches>`;
      workbookXml = `${workbookXml.slice(0, existingPivotCaches.start)}${merged}${workbookXml.slice(existingPivotCaches.end)}`;
    } else {
      const pivotCachesXml = `<pivotCaches>${newCacheElements.join('')}</pivotCaches>`;
      const targetPos = WORKBOOK_ORDER.indexOf('pivotCaches');
      const later = directChildren(workbookXml).find((child) => WORKBOOK_ORDER.indexOf(child.name) > targetPos);
      if (later !== undefined) {
        workbookXml = `${workbookXml.slice(0, later.start)}${pivotCachesXml}${workbookXml.slice(later.start)}`;
      } else {
        const closing = workbookXml.lastIndexOf('</');
        workbookXml =
          closing < 0
            ? `${workbookXml}${pivotCachesXml}`
            : `${workbookXml.slice(0, closing)}${pivotCachesXml}${workbookXml.slice(closing)}`;
      }
    }
    archive['xl/workbook.xml'] = strToU8(workbookXml);
  }

  // Per-sheet pivot tables: attach via sheet `.rels` and pivotTable `.rels` (never `<pivotTables>` in `sheetN.xml`).
  const pivotsBySheet = new Map<number, PivotTableModel[]>();
  for (const { sheetIndex, pivot } of allPivots) {
    const list = pivotsBySheet.get(sheetIndex) ?? [];
    list.push(pivot);
    pivotsBySheet.set(sheetIndex, list);
  }

  for (const [sheetIndex, pivots] of pivotsBySheet) {
    const sheetPart = partPaths[sheetIndex];
    if (sheetPart === undefined) continue;
    const sheetRels = readRelationships(archive, sheetPart);

    for (const pivot of pivots) {
      const cacheInfo = cacheParts.get(pivot.cacheId);
      if (cacheInfo === undefined) continue;
      const tablePart = `xl/pivotTables/pivotTable${tableIndex}.xml`;
      tableIndex += 1;

      const relId = freeRelationshipId(sheetRels, 'cfpvt');
      sheetRels.push({ id: relId, type: REL_PIVOT_TABLE, target: '', part: tablePart, element: '' });

      let xml =
        !pivot.editable && pivot.rawXml !== undefined
          ? pivot.rawXml
          : serializePivotTable(model, model.sheets[sheetIndex]!, pivot, cacheInfo.writtenCacheId);
      if (!pivot.editable && cacheInfo.writtenCacheId !== pivot.cacheId) {
        xml = withAttribute(xml, 'cacheId', String(cacheInfo.writtenCacheId));
      }
      archive[tablePart] = strToU8(xml);
      ensureContentType(archive, tablePart, CT_PIVOT_TABLE);

      // ECMA-376 requires each pivotTableN.xml to have a `.rels` part pointing to its pivotCacheDefinition.
      archive[relationshipsPartOf(tablePart)] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="${NS_REL}">` +
          `<Relationship Id="rId1" Type="${REL_PIVOT_CACHE}" Target="${escapeAttr(relativeTarget(tablePart, cacheInfo.defPart))}"/>` +
          `</Relationships>`,
      );

      addRelationship(archive, sheetPart, {
        id: relId,
        type: REL_PIVOT_TABLE,
        target: relativeTarget(sheetPart, tablePart),
      });
    }
  }

  return true;
}

/**
 * Writes modelled pivot tables into a package after the hybrid patches.
 *
 * @param bytes Package produced by the hybrid writer.
 * @param model Workbook owning the pivots.
 * @param report Optional compatibility report for surfacing failures.
 * @returns The package with pivot parts attached.
 */
export function applyPivots(
  bytes: Uint8Array,
  model: WorkbookModel,
  report?: CompatibilityReport,
): Uint8Array {
  if (!workbookHasPivots(model)) return bytes;
  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    if (report !== undefined) reportDegradation(report, 'pivotTables');
    return bytes;
  }
  if (!applyPivotsArchive(archive, model)) return bytes;
  return zipSync(archive, { level: 6 });
}

/**
 * Reports whether the workbook holds at least one modelled pivot.
 *
 * @param model Workbook to inspect.
 * @returns True when a sheet carries pivots.
 */
export function workbookHasPivots(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.pivots?.length ?? 0) > 0);
}

function parsePivotDefinition(
  xml: string,
  cache: { definition: string; records?: string } | undefined,
): PivotTableModel {
  const root = findElement(xml, 'pivotTableDefinition');
  const attrs = root === undefined ? '' : root.attributes;
  const rawName = attributeOf(`<x ${attrs}>`, 'name');
  const name = rawName === undefined ? 'PivotTable' : decodeText(rawName);
  const cacheId = Number(attributeOf(`<x ${attrs}>`, 'cacheId') ?? '0');
  const locationEl = childElement(root?.body ?? '', 'location');
  const location = attributeOf(locationEl ?? '', 'ref')?.split(':')[0] ?? 'A1';

  const cacheFieldsInfo = readCacheFields(cache?.definition ?? '');
  const fieldNames = cacheFieldsInfo.map((f) => f.name);
  const calculatedFields: PivotCalculatedFieldModel[] = cacheFieldsInfo
    .filter((f): f is { name: string; formula: string } => f.formula !== undefined)
    .map((f) => ({ name: f.name, formula: f.formula }));
  const pivotFields = childElements(root?.body ?? '', 'pivotField');
  const rowFields: string[] = [];
  const colFields: string[] = [];
  const pageFields: string[] = [];
  const dataFields: PivotDataFieldModel[] = [];

  const rowFieldEls = childElements(childElement(root?.body ?? '', 'rowFields') ?? '', 'field');
  for (const field of rowFieldEls) {
    const index = Number(attributeOf(field, 'x') ?? '-1');
    if (index >= 0 && fieldNames[index] !== undefined) rowFields.push(fieldNames[index]!);
  }
  const colFieldEls = childElements(childElement(root?.body ?? '', 'colFields') ?? '', 'field');
  for (const field of colFieldEls) {
    const index = Number(attributeOf(field, 'x') ?? '-1');
    // Excel uses x="-2" for the values field placeholder.
    if (index >= 0 && fieldNames[index] !== undefined) colFields.push(fieldNames[index]!);
  }
  const pageFieldEls = childElements(childElement(root?.body ?? '', 'pageFields') ?? '', 'pageField');
  for (const field of pageFieldEls) {
    const index = Number(attributeOf(field, 'fld') ?? '-1');
    if (index >= 0 && fieldNames[index] !== undefined) pageFields.push(fieldNames[index]!);
  }
  for (const field of childElements(childElement(root?.body ?? '', 'dataFields') ?? '', 'dataField')) {
    const index = Number(attributeOf(field, 'fld') ?? '-1');
    const nameAttr = attributeOf(field, 'name');
    const subtotal = attributeOf(field, 'subtotal') ?? 'sum';
    if (index >= 0 && fieldNames[index] !== undefined) {
      dataFields.push({
        name: fieldNames[index]!,
        aggregation: OOXML_TO_AGG[subtotal] ?? 'sum',
        ...(nameAttr === undefined ? {} : { caption: decodeText(nameAttr) }),
      });
    }
  }

  const source = readCacheSource(cache?.definition ?? '');
  const editable =
    fieldNames.length > 0 &&
    dataFields.length > 0 &&
    source !== undefined &&
    pivotFields.length === fieldNames.length;

  return {
    id: nextPivotId(),
    name,
    cacheId: Number.isFinite(cacheId) ? cacheId : 0,
    sourceRef: source ?? 'A1',
    location,
    rowFields,
    colFields,
    pageFields,
    dataFields: dataFields.length > 0 ? dataFields : [{ name: fieldNames[0] ?? 'Field1', aggregation: 'sum' }],
    ...(calculatedFields.length > 0 ? { calculatedFields } : {}),
    editable,
    ...(!editable ? { rawXml: xml } : {}),
    ...(!editable && cache?.definition !== undefined ? { rawCacheDefinitionXml: cache.definition } : {}),
    ...(!editable && cache?.records !== undefined ? { rawCacheRecordsXml: cache.records } : {}),
  };
}

function readCacheFields(definition: string): Array<{ name: string; formula?: string }> {
  const fields = childElements(childElement(definition, 'cacheFields') ?? definition, 'cacheField');
  return fields.map((field, index) => {
    const raw = attributeOf(field, 'name');
    const name = raw === undefined ? `Field${index + 1}` : decodeText(raw);
    const rawFormula = attributeOf(field, 'formula');
    return rawFormula === undefined ? { name } : { name, formula: decodeText(rawFormula) };
  });
}

function readCacheSource(definition: string): string | undefined {
  const source = childElement(definition, 'worksheetSource');
  if (source === undefined) return undefined;
  const ref = attributeOf(source, 'ref');
  const rawSheet = attributeOf(source, 'sheet');
  const sheet = rawSheet === undefined ? undefined : decodeText(rawSheet);
  if (ref === undefined) return undefined;
  return sheet === undefined ? ref : `'${sheet.replace(/'/g, "''")}'!${ref}`;
}

function buildCacheParts(
  workbook: WorkbookModel,
  sheet: SheetModel,
  pivot: PivotTableModel,
): { definition: string; records: string } {
  const sourceSheet = resolvePivotSourceSheet(workbook, pivot, sheet) ?? sheet;
  const range = parsePivotSourceRange(pivot.sourceRef);
  if (range === undefined) return { definition: emptyCacheDefinition(), records: emptyCacheRecords() };
  const headers = pivotFieldNames(sourceSheet, range);
  const shared: string[][] = headers.map(() => []);
  const sharedIndex: Map<string, number>[] = headers.map(() => new Map());
  const recordRows: string[] = [];

  for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
    const cells: string[] = [];
    headers.forEach((_, fieldIndex) => {
      const col = range.start.col + fieldIndex;
      const modelCell = sourceSheet.cells.get(toCellKey({ row, col }));
      if (modelCell === undefined || modelCell.v === undefined || modelCell.t === 'z') {
        cells.push('<m/>');
        return;
      }
      if (modelCell.t === 'n' || modelCell.t === 'd') {
        cells.push(`<n v="${Number(modelCell.v)}"/>`);
        return;
      }
      if (modelCell.t === 'b') {
        cells.push(`<b v="${modelCell.v === true ? '1' : '0'}"/>`);
        return;
      }
      const text = String(modelCell.v);
      let index = sharedIndex[fieldIndex]!.get(text);
      if (index === undefined) {
        index = shared[fieldIndex]!.length;
        shared[fieldIndex]!.push(text);
        sharedIndex[fieldIndex]!.set(text, index);
      }
      cells.push(`<x v="${index}"/>`);
    });
    recordRows.push(`<r>${cells.join('')}</r>`);
  }

  const sheetName = sourceSheet.name;
  const a1 = absoluteA1(range);
  const sourceCacheFields = headers.map((name, index) => {
    const items = shared[index] ?? [];
    const sharedItems =
      items.length === 0
        ? '<sharedItems/>'
        : `<sharedItems count="${items.length}">${items.map((item) => `<s v="${escapeAttr(item)}"/>`).join('')}</sharedItems>`;
    return `<cacheField name="${escapeAttr(name)}" numFmtId="0">${sharedItems}</cacheField>`;
  });
  const calcCacheFields = (pivot.calculatedFields ?? []).map(
    (cf) =>
      `<cacheField name="${escapeAttr(cf.name)}" formula="${escapeAttr(cf.formula)}" databaseField="0" numFmtId="0"/>`,
  );
  const allCacheFields = [...sourceCacheFields, ...calcCacheFields];

  const definition =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_R}" r:id="rId1" ` +
    `refreshOnLoad="1" refreshedBy="CellForge" createdVersion="8" refreshedVersion="8" ` +
    `minRefreshableVersion="3" recordCount="${recordRows.length}">` +
    `<cacheSource type="worksheet"><worksheetSource ref="${a1}" sheet="${escapeAttr(sheetName)}"/></cacheSource>` +
    `<cacheFields count="${allCacheFields.length}">${allCacheFields.join('')}</cacheFields>` +
    `</pivotCacheDefinition>`;

  const records =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotCacheRecords xmlns="${NS_MAIN}" xmlns:r="${NS_R}" count="${recordRows.length}">` +
    `${recordRows.join('')}` +
    `</pivotCacheRecords>`;

  return { definition, records };
}

function serializePivotTable(
  workbook: WorkbookModel,
  sheet: SheetModel,
  pivot: PivotTableModel,
  cacheId: number,
): string {
  const sourceSheet = resolvePivotSourceSheet(workbook, pivot, sheet) ?? sheet;
  const range = parsePivotSourceRange(pivot.sourceRef);
  const sourceHeaders = range === undefined ? pivot.rowFields : pivotFieldNames(sourceSheet, range);
  const headers = [...sourceHeaders, ...(pivot.calculatedFields ?? []).map((cf) => cf.name)];
  const indexOf = (name: string): number => {
    const exact = headers.indexOf(name);
    if (exact >= 0) return exact;
    const lower = name.toLocaleLowerCase();
    const ci = headers.findIndex((h) => h.toLocaleLowerCase() === lower);
    return ci < 0 ? 0 : ci;
  };

  const pivotFields = headers
    .map((name) => {
      const axis = pivot.rowFields.includes(name)
        ? ' axis="axisRow"'
        : pivot.colFields.includes(name)
          ? ' axis="axisCol"'
          : pivot.pageFields.includes(name)
            ? ' axis="axisPage"'
            : '';
      const dataField = pivot.dataFields.some((field) => field.name === name);
      const attrs = [axis, dataField ? ' dataField="1"' : '', ' showAll="0"'].join('');
      return `<pivotField${attrs}/>`;
    })
    .join('');

  const rowFields =
    pivot.rowFields.length === 0
      ? ''
      : `<rowFields count="${pivot.rowFields.length}">${pivot.rowFields
          .map((name) => `<field x="${indexOf(name)}"/>`)
          .join('')}</rowFields>`;
  const colFields =
    pivot.colFields.length === 0 && pivot.dataFields.length <= 1
      ? ''
      : `<colFields count="${pivot.colFields.length + (pivot.dataFields.length > 1 ? 1 : 0)}">${pivot.colFields
          .map((name) => `<field x="${indexOf(name)}"/>`)
          .join('')}${pivot.dataFields.length > 1 ? '<field x="-2"/>' : ''}</colFields>`;
  const pageFields =
    pivot.pageFields.length === 0
      ? ''
      : `<pageFields count="${pivot.pageFields.length}">${pivot.pageFields
          .map((name) => `<pageField fld="${indexOf(name)}" hier="-1"/>`)
          .join('')}</pageFields>`;
  const dataFields = `<dataFields count="${pivot.dataFields.length}">${pivot.dataFields
    .map((field, index) => {
      const caption = field.caption ?? `Sum of ${field.name}`;
      return (
        `<dataField name="${escapeAttr(caption)}" fld="${indexOf(field.name)}" ` +
        `baseField="0" baseItem="0" subtotal="${AGG_TO_OOXML[field.aggregation]}"` +
        (index === 0 ? '' : ` numFmtId="0"`) +
        `/>`
      );
    })
    .join('')}</dataFields>`;

  const locationRef = pivot.location.includes(':') ? pivot.location : `${pivot.location}:${pivot.location}`;

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotTableDefinition xmlns="${NS_MAIN}" name="${escapeAttr(pivot.name)}" cacheId="${cacheId}" ` +
    `dataOnRows="0" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" ` +
    `applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" ` +
    `dataCaption="Values" updatedVersion="8" minRefreshableVersion="3" useAutoFormatting="1" ` +
    `itemPrintTitles="1" createdVersion="8" indent="0" outline="1" outlineData="1" ` +
    `multipleFieldFilters="0">` +
    `<location ref="${escapeAttr(locationRef)}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/>` +
    `<pivotFields count="${headers.length}">${pivotFields}</pivotFields>` +
    `${rowFields}${colFields}${pageFields}${dataFields}` +
    `</pivotTableDefinition>`
  );
}

function emptyCacheDefinition(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_R}" r:id="rId1" refreshOnLoad="1" ` +
    `refreshedBy="CellForge" recordCount="0"><cacheSource type="worksheet"><worksheetSource ref="A1" sheet="Sheet1"/>` +
    `</cacheSource><cacheFields count="0"/></pivotCacheDefinition>`
  );
}

function emptyCacheRecords(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotCacheRecords xmlns="${NS_MAIN}" count="0"/>`
  );
}

function resolveCacheRecordsPart(model: WorkbookModel, definitionPart: string): string | undefined {
  const rels = model.preservedParts.get(relationshipsPartOf(definitionPart));
  if (rels === undefined) return undefined;
  for (const rel of childElements(strFromU8(rels), 'Relationship')) {
    const type = attributeOf(rel, 'Type') ?? '';
    if (!type.endsWith('/pivotCacheRecords')) continue;
    const target = attributeOf(rel, 'Target');
    if (target === undefined) continue;
    return resolveTarget(definitionPart, decodeText(target));
  }
  return undefined;
}

function absoluteA1(range: { start: { row: number; col: number }; end: { row: number; col: number } }): string {
  const cell = (row: number, col: number): string => `$${columnIndexToName(col)}$${row + 1}`;
  const start = cell(range.start.row, range.start.col);
  const end = cell(range.end.row, range.end.col);
  return start === end ? start : `${start}:${end}`;
}

function nextPartIndex(archive: Record<string, Uint8Array>, model: WorkbookModel, pattern: RegExp): number {
  let max = 0;
  for (const name of [...Object.keys(archive), ...model.preservedParts.keys()]) {
    const match = pattern.exec(name);
    if (match !== null) max = Math.max(max, Number(match[1]));
  }
  return max + 1;
}
