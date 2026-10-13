/**
 * Pivot tables: read from a package into the model, write back as real Excel
 * pivotTable / pivotCache parts that openpyxl, LibreOffice, and Excel can open.
 *
 * Editable pivots are regenerated from {@link PivotTableModel}. Imported tables
 * keep their parts verbatim on the model and are rewritten byte for byte.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';

import {
  nextPivotId,
  parsePivotSourceRange,
  pivotFieldNames,
  resolvePivotSourceSheet,
  toCellKey,
  type PivotAggregation,
  type PivotDataFieldModel,
  type PivotTableModel,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import { safeUnzip } from './archive.js';
import {
  attributeOf,
  childElement,
  childElements,
  escapeText,
  findElement,
} from './xml-text.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_PIVOT_TABLE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable';
const REL_PIVOT_CACHE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition';
const REL_PIVOT_RECORDS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords';
const CT_PIVOT_TABLE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';
const CT_PIVOT_CACHE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
const CT_PIVOT_RECORDS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml';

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
 * Lifts pivot tables out of preserved archive parts into {@link SheetModel.pivots}.
 *
 * Parts that are modelled are removed from `preservedParts` so the writer
 * regenerates them.
 *
 * @param model Workbook built from a file.
 */
export function extractPivots(model: WorkbookModel): void {
  type CacheEntry = { definition: string; records?: string; defPart: string; recordsPart?: string; relId: string };
  const cacheById = new Map<number, CacheEntry>();

  // Index cache definitions named from workbook.xml.
  const cacheElements = model.preservedWorkbookElements.get('pivotCaches') ?? [];
  for (const element of cacheElements) {
    for (const cache of childElements(element, 'pivotCache')) {
      const cacheId = Number(attributeOf(cache, 'cacheId') ?? '');
      const relId = attributeOf(cache, 'r:id') ?? attributeOf(cache, 'id');
      if (!Number.isFinite(cacheId) || relId === undefined) continue;
      const rel = (model.preservedWorkbookRelationships ?? []).find((entry) =>
        entry.element.includes(`Id="${relId}"`),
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
      // Excel-authored pivots stay on the hybrid preserved path so their package
      // shape (and LibreOffice refresh) is unchanged. Only caches this application
      // stamped with refreshedBy="CellForge" are lifted into the model.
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

  // Only strip workbook cache naming for caches we actually lifted. Orphan
  // pivot parts without a sheet relationship stay on the hybrid preserved path.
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
        [...consumedCacheIds].map((id) => cacheById.get(id)?.defPart).filter((part): part is string => part !== undefined),
      );
      model.preservedWorkbookRelationships = model.preservedWorkbookRelationships.filter((entry) => {
        if (entry.partName !== undefined && consumedParts.has(entry.partName)) return false;
        return true;
      });
      if (model.preservedWorkbookRelationships.length === 0) {
        model.preservedWorkbookRelationships = undefined;
      }
    }
  }
}

/**
 * Writes modelled pivot tables into a package after the hybrid patches.
 *
 * @param bytes Package produced by the hybrid writer.
 * @param model Workbook owning the pivots.
 * @returns The package with pivot parts attached.
 */
export function applyPivots(bytes: Uint8Array, model: WorkbookModel): Uint8Array {
  if (!workbookHasPivots(model)) return bytes;
  const archive = safeUnzip(bytes);
  const partPaths = sheetPartPaths(archive);
  let tableIndex = nextPartIndex(archive, model, /^xl\/pivotTables\/pivotTable(\d+)\.xml$/);
  let cacheIndex = nextPartIndex(archive, model, /^xl\/pivotCache\/pivotCacheDefinition(\d+)\.xml$/);

  const cacheParts = new Map<number, { defPart: string; recordsPart: string; relId: string }>();
  const allPivots: { sheetIndex: number; pivot: PivotTableModel }[] = [];
  model.sheets.forEach((sheet, sheetIndex) => {
    for (const pivot of sheet.pivots ?? []) allPivots.push({ sheetIndex, pivot });
  });

  // Emit one cache part per cacheId.
  for (const { sheetIndex, pivot } of allPivots) {
    if (cacheParts.has(pivot.cacheId)) continue;
    const sheet = model.sheets[sheetIndex]!;
    const defPart = `xl/pivotCache/pivotCacheDefinition${cacheIndex}.xml`;
    const recordsPart = `xl/pivotCache/pivotCacheRecords${cacheIndex}.xml`;
    const relId = `cfpv${cacheIndex}`;
    cacheIndex += 1;
    // Prefer the imported parts when present: regenerating a real Excel pivot
    // from a partial field model loses layout options LibreOffice and Excel keep.
    // Created pivots have no raw cache and are built from the source range.
    if (pivot.rawCacheDefinitionXml !== undefined && pivot.rawCacheRecordsXml !== undefined) {
      let defXml = pivot.rawCacheDefinitionXml;
      // Parts are renumbered on write; the definition must name the relationship
      // we emit below as rId1. That is the only attribute we touch on an import.
      if (/\br:id="/.test(defXml)) defXml = defXml.replace(/\br:id="[^"]*"/, 'r:id="rId1"');
      else defXml = defXml.replace(/<pivotCacheDefinition\b/, `<pivotCacheDefinition xmlns:r="${NS_R}" r:id="rId1"`);
      archive[defPart] = strToU8(defXml);
      archive[recordsPart] = strToU8(pivot.rawCacheRecordsXml);
    } else {
      const built = buildCacheParts(model, sheet, pivot);
      archive[defPart] = strToU8(built.definition);
      archive[recordsPart] = strToU8(built.records);
    }
    archive[relationshipsPartOf(defPart)] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="${NS_REL}">` +
        `<Relationship Id="rId1" Type="${REL_PIVOT_RECORDS}" Target="pivotCacheRecords${cacheIndex - 1}.xml"/>` +
        `</Relationships>`,
    );
    // Fix records target to match the actual file name.
    const recordsFile = recordsPart.slice(recordsPart.lastIndexOf('/') + 1);
    archive[relationshipsPartOf(defPart)] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="${NS_REL}">` +
        `<Relationship Id="rId1" Type="${REL_PIVOT_RECORDS}" Target="${recordsFile}"/>` +
        `</Relationships>`,
    );
    // Point a generated definition at its records relationship. Imported
    // definitions already name their own r:id; leave them untouched.
    if (pivot.rawCacheDefinitionXml === undefined) {
      let defXml = strFromU8(archive[defPart]!);
      if (!/\br:id=/.test(defXml)) {
        defXml = defXml.replace(/<pivotCacheDefinition\b/, `<pivotCacheDefinition xmlns:r="${NS_R}" r:id="rId1"`);
      } else {
        defXml = defXml.replace(/\br:id="[^"]*"/, 'r:id="rId1"');
      }
      archive[defPart] = strToU8(defXml);
    }
    ensureContentType(archive, defPart, CT_PIVOT_CACHE);
    ensureContentType(archive, recordsPart, CT_PIVOT_RECORDS);
    cacheParts.set(pivot.cacheId, { defPart, recordsPart, relId });
  }

  // Workbook pivotCaches + relationships.
  const workbookRelsName = 'xl/_rels/workbook.xml.rels';
  let workbookRels = archive[workbookRelsName] === undefined ? '' : strFromU8(archive[workbookRelsName]!);
  // Drop previous pivot cache relationships we may re-emit.
  workbookRels = workbookRels.replace(
    new RegExp(`<Relationship[^>]*Type="${escapeRegExp(REL_PIVOT_CACHE)}"[^>]*/>`, 'g'),
    '',
  );
  const cacheElements: string[] = [];
  for (const [cacheId, parts] of cacheParts) {
    const target = parts.defPart.replace(/^xl\//, '');
    const rel =
      `<Relationship Id="${parts.relId}" Type="${REL_PIVOT_CACHE}" Target="${target}"/>`;
    const end = workbookRels.lastIndexOf('</Relationships>');
    workbookRels =
      end < 0
        ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="${NS_REL}">${rel}</Relationships>`
        : `${workbookRels.slice(0, end)}${rel}${workbookRels.slice(end)}`;
    cacheElements.push(`<pivotCache cacheId="${cacheId}" r:id="${parts.relId}"/>`);
  }
  archive[workbookRelsName] = strToU8(workbookRels);

  let workbookXml = strFromU8(archive['xl/workbook.xml']!);
  workbookXml = workbookXml
    .replace(/<(?:\w+:)?pivotCaches\b[^>]*\/>/g, '')
    .replace(/<(?:\w+:)?pivotCaches\b[^>]*>[\s\S]*?<\/(?:\w+:)?pivotCaches\s*>/g, '');
  if (!/\bxmlns:r=/.test(workbookXml)) {
    workbookXml = workbookXml.replace(/<(\w+:)?workbook\b/, `<$1workbook xmlns:r="${NS_R}"`);
  }
  const pivotCachesXml = `<pivotCaches>${cacheElements.join('')}</pivotCaches>`;
  // CT_Workbook places pivotCaches after calcPr.
  if (workbookXml.includes('</calcPr>') || workbookXml.includes('<calcPr')) {
    workbookXml = workbookXml.replace(
      /(<calcPr\b[^>]*\/>|<\/calcPr>)/,
      (match) => `${match}${pivotCachesXml}`,
    );
  } else {
    const closing = workbookXml.lastIndexOf('</');
    workbookXml =
      closing < 0 ? `${workbookXml}${pivotCachesXml}` : `${workbookXml.slice(0, closing)}${pivotCachesXml}${workbookXml.slice(closing)}`;
  }
  archive['xl/workbook.xml'] = strToU8(workbookXml);

  // Per-sheet pivot tables.
  const pivotsBySheet = new Map<number, PivotTableModel[]>();
  for (const { sheetIndex, pivot } of allPivots) {
    const list = pivotsBySheet.get(sheetIndex) ?? [];
    list.push(pivot);
    pivotsBySheet.set(sheetIndex, list);
  }

  for (const [sheetIndex, pivots] of pivotsBySheet) {
    const sheetPart = partPaths[sheetIndex];
    if (sheetPart === undefined) continue;
    const sheetRelsName = relationshipsPartOf(sheetPart);
    let sheetRels = archive[sheetRelsName] === undefined ? '' : strFromU8(archive[sheetRelsName]!);
    sheetRels = sheetRels.replace(
      new RegExp(`<Relationship[^>]*Type="${escapeRegExp(REL_PIVOT_TABLE)}"[^>]*/>`, 'g'),
      '',
    );
    const tableRefs: string[] = [];
    pivots.forEach((pivot, index) => {
      const tablePart = `xl/pivotTables/pivotTable${tableIndex}.xml`;
      tableIndex += 1;
      const relId = `cfpvt${sheetIndex + 1}_${index + 1}`;
      const xml =
        pivot.rawXml !== undefined
          ? pivot.rawXml
          : serializePivotTable(model, model.sheets[sheetIndex]!, pivot);
      archive[tablePart] = strToU8(xml);
      ensureContentType(archive, tablePart, CT_PIVOT_TABLE);
      const target = `../pivotTables/${tablePart.slice(tablePart.lastIndexOf('/') + 1)}`;
      const rel = `<Relationship Id="${relId}" Type="${REL_PIVOT_TABLE}" Target="${target}"/>`;
      const end = sheetRels.lastIndexOf('</Relationships>');
      sheetRels =
        end < 0
          ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
            `<Relationships xmlns="${NS_REL}">${rel}</Relationships>`
          : `${sheetRels.slice(0, end)}${rel}${sheetRels.slice(end)}`;
      tableRefs.push(`<pivotTablePart r:id="${relId}"/>`);
    });
    archive[sheetRelsName] = strToU8(sheetRels);

    let sheetXml = strFromU8(archive[sheetPart]!);
    sheetXml = sheetXml
      .replace(/<(?:\w+:)?pivotTables\b[^>]*\/>/g, '')
      .replace(/<(?:\w+:)?pivotTables\b[^>]*>[\s\S]*?<\/(?:\w+:)?pivotTables\s*>/g, '');
    if (!/\bxmlns:r=/.test(sheetXml)) {
      sheetXml = sheetXml.replace(/<(\w+:)?worksheet\b/, `<$1worksheet xmlns:r="${NS_R}"`);
    }
    const pivotTablesXml = `<pivotTables count="${tableRefs.length}">${tableRefs.join('')}</pivotTables>`;
    const closing = sheetXml.lastIndexOf('</');
    archive[sheetPart] = strToU8(
      closing < 0 ? `${sheetXml}${pivotTablesXml}` : `${sheetXml.slice(0, closing)}${pivotTablesXml}${sheetXml.slice(closing)}`,
    );
  }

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
  const name = attributeOf(`<x ${attrs}>`, 'name') ?? 'PivotTable';
  const cacheId = Number(attributeOf(`<x ${attrs}>`, 'cacheId') ?? '0');
  const locationEl = childElement(root?.body ?? '', 'location');
  const location = attributeOf(locationEl ?? '', 'ref')?.split(':')[0] ?? 'A1';

  const fieldNames = readCacheFieldNames(cache?.definition ?? '');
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
        ...(nameAttr === undefined ? {} : { caption: nameAttr }),
      });
    }
  }

  // When field metadata is incomplete, keep the part verbatim and mark non-editable.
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
    editable,
    rawXml: xml,
    ...(cache?.definition === undefined ? {} : { rawCacheDefinitionXml: cache.definition }),
    ...(cache?.records === undefined ? {} : { rawCacheRecordsXml: cache.records }),
  };
}

function readCacheFieldNames(definition: string): string[] {
  const fields = childElements(childElement(definition, 'cacheFields') ?? definition, 'cacheField');
  return fields.map((field, index) => attributeOf(field, 'name') ?? `Field${index + 1}`);
}

function readCacheSource(definition: string): string | undefined {
  const source = childElement(definition, 'worksheetSource');
  if (source === undefined) return undefined;
  const ref = attributeOf(source, 'ref');
  const sheet = attributeOf(source, 'sheet');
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
  if (range === undefined) return { definition: emptyCacheDefinition(pivot), records: emptyCacheRecords() };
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
  const cacheFields = headers
    .map((name, index) => {
      const items = shared[index] ?? [];
      const sharedItems =
        items.length === 0
          ? '<sharedItems/>'
          : `<sharedItems count="${items.length}">${items.map((item) => `<s v="${escapeAttr(item)}"/>`).join('')}</sharedItems>`;
      return `<cacheField name="${escapeAttr(name)}" numFmtId="0">${sharedItems}</cacheField>`;
    })
    .join('');

  const definition =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_R}" r:id="rId1" ` +
    `refreshOnLoad="1" refreshedBy="CellForge" createdVersion="8" refreshedVersion="8" ` +
    `minRefreshableVersion="3" recordCount="${recordRows.length}">` +
    `<cacheSource type="worksheet"><worksheetSource ref="${a1}" sheet="${escapeAttr(sheetName)}"/></cacheSource>` +
    `<cacheFields count="${headers.length}">${cacheFields}</cacheFields>` +
    `</pivotCacheDefinition>`;

  const records =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotCacheRecords xmlns="${NS_MAIN}" xmlns:r="${NS_R}" count="${recordRows.length}">` +
    `${recordRows.join('')}` +
    `</pivotCacheRecords>`;

  return { definition, records };
}

function serializePivotTable(workbook: WorkbookModel, sheet: SheetModel, pivot: PivotTableModel): string {
  const sourceSheet = resolvePivotSourceSheet(workbook, pivot, sheet) ?? sheet;
  const range = parsePivotSourceRange(pivot.sourceRef);
  const headers = range === undefined ? pivot.rowFields : pivotFieldNames(sourceSheet, range);
  const indexOf = (name: string): number => {
    const index = headers.indexOf(name);
    return index < 0 ? 0 : index;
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
      const attrs = [
        axis,
        dataField ? ' dataField="1"' : '',
        ' showAll="0"',
      ].join('');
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

  // Estimate a location rectangle from the top-left; Excel refreshes on open.
  const locationRef = pivot.location.includes(':') ? pivot.location : `${pivot.location}:${pivot.location}`;

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotTableDefinition xmlns="${NS_MAIN}" name="${escapeAttr(pivot.name)}" cacheId="${pivot.cacheId}" ` +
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

function emptyCacheDefinition(pivot: PivotTableModel): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_R}" r:id="rId1" refreshOnLoad="1" ` +
    `recordCount="0"><cacheSource type="worksheet"><worksheetSource ref="A1" sheet="Sheet1"/>` +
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
    return resolveRelationshipTarget(definitionPart, target);
  }
  return undefined;
}

function absoluteA1(range: { start: { row: number; col: number }; end: { row: number; col: number } }): string {
  const cell = (row: number, col: number): string => `$${colName(col)}$${row + 1}`;
  const start = cell(range.start.row, range.start.col);
  const end = cell(range.end.row, range.end.col);
  return start === end ? start : `${start}:${end}`;
}

function colName(col: number): string {
  let name = '';
  let index = col;
  do {
    name = String.fromCharCode((index % 26) + 65) + name;
    index = Math.floor(index / 26) - 1;
  } while (index >= 0);
  return name;
}

function escapeAttr(value: string): string {
  return escapeText(value).replace(/"/g, '&quot;');
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function ensureContentType(archive: Record<string, Uint8Array>, partName: string, contentType: string): void {
  const typesName = '[Content_Types].xml';
  const types = archive[typesName];
  if (types === undefined) return;
  let xml = strFromU8(types);
  const partPath = `/${partName}`;
  if (xml.includes(`PartName="${partPath}"`)) return;
  const override = `<Override PartName="${partPath}" ContentType="${contentType}"/>`;
  const closing = xml.lastIndexOf('</Types>');
  if (closing < 0) return;
  archive[typesName] = strToU8(`${xml.slice(0, closing)}${override}${xml.slice(closing)}`);
}

function stripContentType(model: WorkbookModel, partName: string): void {
  const types = model.preservedContentTypes;
  if (types === undefined) return;
  const partPath = `/${partName.replace(/^\/+/, '')}`;
  const next = types.replace(
    new RegExp(`<Override\\b[^>]*PartName="${escapeRegExp(partPath)}"[^>]*/>`, 'g'),
    '',
  );
  if (next !== types) model.preservedContentTypes = next;
}

function relationshipsPartOf(partName: string): string {
  const slash = partName.lastIndexOf('/');
  return `${partName.slice(0, slash)}/_rels/${partName.slice(slash + 1)}.rels`;
}

function resolveRelationshipTarget(fromPart: string, target: string): string | undefined {
  if (/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(target)) return undefined;
  if (target.startsWith('/')) return target.replace(/^\/+/, '');
  const folder = fromPart.slice(0, fromPart.lastIndexOf('/'));
  const resolved: string[] = [];
  for (const segment of `${folder}/${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') resolved.pop();
    else resolved.push(segment);
  }
  return resolved.join('/');
}

function sheetPartPaths(archive: Record<string, Uint8Array>): (string | undefined)[] {
  const workbookRels = archive['xl/_rels/workbook.xml.rels'];
  if (workbookRels === undefined) return [];
  const paths: (string | undefined)[] = [];
  for (const rel of childElements(strFromU8(workbookRels), 'Relationship')) {
    const type = attributeOf(rel, 'Type') ?? '';
    if (!type.endsWith('/worksheet')) continue;
    const target = attributeOf(rel, 'Target');
    paths.push(target === undefined ? undefined : resolveRelationshipTarget('xl/workbook.xml', target));
  }
  return paths;
}

function nextPartIndex(archive: Record<string, Uint8Array>, model: WorkbookModel, pattern: RegExp): number {
  let max = 0;
  for (const name of [...Object.keys(archive), ...model.preservedParts.keys()]) {
    const match = pattern.exec(name);
    if (match !== null) max = Math.max(max, Number(match[1]));
  }
  return max + 1;
}
