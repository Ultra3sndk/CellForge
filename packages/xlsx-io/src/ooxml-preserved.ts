/**
 * Preserved OOXML elements, parts, relationships, content types, workbook views,
 * and dynamic-array (`XLDAPR`) metadata markers.
 */

import type { PreservedRelationshipModel, WorkbookModel } from '@cellforge/model';
import { strFromU8, strToU8 } from 'fflate';

import {
  DROPPED_PARTS,
  PRESERVED_ELEMENTS,
  PRESERVED_WORKBOOK_ELEMENTS,
  WORKBOOK_SEQUENCE,
  WRITER_REFERENCED_PARTS,
  findTagEnd,
  insertionPoint,
  isRegeneratedPart,
  lastClosingTagIndex,
  normalizePartKey,
} from './ooxml-shared.js';
import {
  WORKSHEET_SEQUENCE,
  freeRelationshipId,
  readRelationships,
  relationshipsPartOf,
  resolveTarget,
} from './package-parts.js';
import { pageSetupFragments } from './page-setup.js';
import {
  assertXmlBudget,
  attributeOf,
  childElement,
  childElements,
  decodeText,
  directChildren,
  escapeAttribute,
  findElement,
  replaceElement,
  setAttribute,
  withAttribute,
} from './xml-text.js';

/** Elements kept verbatim, per worksheet index then per element name. */
export type WorkbookPreserved = Map<number, Map<string, string[]>>;

/** Archive entries kept byte for byte, keyed by entry name. */
export type PreservedParts = Map<string, Uint8Array>;

/** One relationship to restore, under the id it is written with. */
export interface RestoredRelationship {
  id: string;
  element: string;
}

/** Relationships to restore for one part. */
export interface SheetRelationships {
  restored: RestoredRelationship[];
  /** Relationship id as the file stated it, to the id it is written under. */
  idMap: Map<string, string>;
}

/** Relationships to restore, keyed by worksheet index. */
export type WorkbookRelationships = Map<number, SheetRelationships>;

/** `workbook.xml` parts a model carries verbatim, and their relationships. */
export interface WorkbookParts {
  elements: Map<string, string[]>;
  relationships?: SheetRelationships;
  /** `<bookViews>` as the file stated it. */
  bookViews?: string;
  /** Index of the worksheet the workbook should open on. */
  activeSheet: number;
  /** Namespace declarations the workbook root has to carry, by prefix. */
  namespaces?: Record<string, string>;
}

/** Container elements whose individual children can be filtered when one child has a dangling `r:id`. */
const FILTERABLE_CONTAINERS = new Set(['hyperlinks', 'tableParts', 'oleObjects', 'controls']);

/**
 * Reads cell-metadata markers (`XLDAPR` dynamic arrays) and detects non-`XLDAPR`
 * metadata types (such as `XLRICHVALUE`) that the regenerated metadata part drops.
 */
export function dynamicArrayCells(
  archive: Record<string, Uint8Array>,
  worksheetParts: readonly (string | undefined)[],
): { marked: Map<string, Set<string>>; richMetadata: boolean } {
  const marked = new Map<string, Set<string>>();
  const part = archive['xl/metadata.xml'];
  if (part === undefined) return { marked, richMetadata: false };

  const xml = strFromU8(part);
  assertXmlBudget(xml, 'xl/metadata.xml');
  const types = childElements(findElement(xml, 'metadataTypes')?.body ?? '', 'metadataType').map(
    (entry) => attributeOf(entry, 'name') ?? '',
  );
  const richMetadata = types.some((name) => name !== '' && name !== 'XLDAPR');
  const isDynamicRecord = childElements(findElement(xml, 'cellMetadata')?.body ?? '', 'bk').map((entry) =>
    childElements(entry, 'rc').some((reference) => {
      const type = attributeOf(reference, 't');
      return type !== undefined && types[Number(type) - 1] === 'XLDAPR';
    }),
  );
  if (!isDynamicRecord.some(Boolean)) return { marked, richMetadata };

  const candidateParts = new Set<string>();
  for (const resolved of worksheetParts) {
    if (resolved !== undefined && archive[resolved] !== undefined) candidateParts.add(resolved);
  }
  for (const name of Object.keys(archive)) {
    if (/^xl\/worksheets\/[^/]+\.xml$/.test(name)) candidateParts.add(name);
  }

  for (const name of candidateParts) {
    const content = archive[name];
    if (content === undefined) continue;
    const sheetXml = strFromU8(content);
    assertXmlBudget(sheetXml, name);
    const references = new Set<string>();
    const tagPattern = /<(?:\w+:)?c(?=[\s/>])/g;
    for (let match = tagPattern.exec(sheetXml); match !== null; match = tagPattern.exec(sheetXml)) {
      const openingEnd = findTagEnd(sheetXml, tagPattern.lastIndex);
      if (openingEnd < 0) break;
      tagPattern.lastIndex = openingEnd + 1;
      const opening = sheetXml.slice(match.index, openingEnd + 1);
      const marker = attributeOf(opening, 'cm');
      const reference = attributeOf(opening, 'r');
      if (marker === undefined || reference === undefined) continue;
      if (isDynamicRecord[Number(marker) - 1] === true) references.add(reference.toUpperCase());
    }
    if (references.size > 0) marked.set(name, references);
  }
  return { marked, richMetadata };
}

/** Collects the elements the model carries verbatim, worksheet by worksheet. */
export function preservedPlan(model: WorkbookModel): WorkbookPreserved {
  const plan: WorkbookPreserved = new Map();
  model.sheets.forEach((sheet, index) => {
    const entries = new Map<string, string[]>();
    for (const name of PRESERVED_ELEMENTS) {
      const fragments = (sheet.preservedElements.get(name) ?? []).filter((fragment) => fragment.trim() !== '');
      if (fragments.length > 0) entries.set(name, fragments);
    }
    if (sheet.pageSetup !== undefined) {
      for (const [name, fragments] of pageSetupFragments(sheet.pageSetup)) entries.set(name, fragments);
    }
    if (entries.size > 0) plan.set(index, entries);
  });
  return plan;
}

/**
 * Reorders direct children of a worksheet when `xlsx-format` writes `<mergeCells>`
 * ahead of `<autoFilter>`, violating `CT_Worksheet` sequence order.
 */
export function normalizeWorksheetOrder(
  archive: Record<string, Uint8Array>,
  partPaths: readonly (string | undefined)[],
): boolean {
  let changed = false;
  for (const partName of partPaths) {
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;
    const xml = strFromU8(part);
    const children = directChildren(xml);
    const mergeCells = children.find((child) => child.name === 'mergeCells');
    const autoFilter = children.find((child) => child.name === 'autoFilter');
    if (mergeCells === undefined || autoFilter === undefined || autoFilter.start < mergeCells.start) {
      continue;
    }
    const filterXml = xml.slice(autoFilter.start, autoFilter.end);
    const withoutFilter = xml.slice(0, autoFilter.start) + xml.slice(autoFilter.end);
    const updated = `${withoutFilter.slice(0, mergeCells.start)}${filterXml}${withoutFilter.slice(mergeCells.start)}`;
    archive[partName] = strToU8(updated);
    changed = true;
  }
  return changed;
}

function rewriteRelationshipIds(fragment: string, idMap: ReadonlyMap<string, string> | undefined): string {
  if (idMap === undefined || idMap.size === 0) return fragment;
  return fragment.replace(/\br:id="([^"]*)"/g, (match, id: string) => {
    const replacement = idMap.get(id);
    return replacement === undefined ? match : `r:id="${replacement}"`;
  });
}

function referencesOnlyRestoredIds(fragment: string, idMap: ReadonlyMap<string, string> | undefined): boolean {
  const references = [...fragment.matchAll(/\br:id="([^"]*)"/g)].map((match) => match[1]!);
  if (references.length === 0) return true;
  return references.every((id) => idMap?.has(id) === true);
}

function withoutDanglingPrinterSettings(fragment: string, idMap: ReadonlyMap<string, string> | undefined): string {
  return fragment.replace(/\s+r:id="([^"]*)"/, (match, id: string) => (idMap?.has(id) === true ? match : ''));
}

function sanitizePreservedFragment(
  name: string,
  fragment: string,
  idMap: ReadonlyMap<string, string> | undefined,
): string | undefined {
  const prepared = name === 'pageSetup' ? withoutDanglingPrinterSettings(fragment, idMap) : fragment;
  if (referencesOnlyRestoredIds(prepared, idMap)) return prepared;
  if (!FILTERABLE_CONTAINERS.has(name)) return undefined;

  const children = directChildren(prepared);
  if (children.length === 0) return undefined;
  const kept: string[] = [];
  for (const child of children) {
    const childXml = prepared.slice(child.start, child.end);
    if (referencesOnlyRestoredIds(childXml, idMap)) kept.push(childXml);
  }
  if (kept.length === 0) return undefined;

  const root = findElement(prepared, name);
  if (root === undefined) return undefined;
  const openTagMatch = /^<((?:\w+:)?[A-Za-z_][\w.-]*)/.exec(prepared.slice(root.start));
  const tagName = openTagMatch?.[1] ?? name;
  let attrs = root.attributes;
  if (attributeOf(attrs, 'count') !== undefined) {
    attrs = setAttribute(attrs, 'count', String(kept.length));
  }
  return `<${tagName}${attrs}>${kept.join('')}</${tagName}>`;
}

/** Puts the elements the model carries verbatim back into a written worksheet. */
export function applyPreserved(
  archive: Record<string, Uint8Array>,
  plan: WorkbookPreserved,
  partPaths: readonly (string | undefined)[],
  relationships: WorkbookRelationships,
): boolean {
  let patched = false;
  for (const [sheetIndex, entries] of plan) {
    const partName = partPaths[sheetIndex];
    if (partName === undefined) continue;
    const part = archive[partName];
    if (part === undefined) continue;

    const updated = insertPreservedElements(
      strFromU8(part),
      entries,
      WORKSHEET_SEQUENCE,
      PRESERVED_ELEMENTS,
      relationships.get(sheetIndex)?.idMap,
    );
    if (updated === undefined) continue;
    archive[partName] = strToU8(updated);
    patched = true;
  }
  return patched;
}

function insertPreservedElements(
  xml: string,
  entries: ReadonlyMap<string, string[]>,
  sequence: readonly string[],
  names: readonly string[],
  idMap: ReadonlyMap<string, string> | undefined,
): string | undefined {
  const existingChildren = new Set(directChildren(xml).map((child) => child.name));
  const byPosition = new Map<number, string[]>();
  for (const name of names) {
    const fragments = entries.get(name);
    if (fragments === undefined || fragments.length === 0) continue;
    if (existingChildren.has(name)) continue;
    const kept: string[] = [];
    for (const fragment of fragments) {
      const sanitized = sanitizePreservedFragment(name, fragment, idMap);
      if (sanitized !== undefined) kept.push(rewriteRelationshipIds(sanitized, idMap));
    }
    if (kept.length === 0) continue;
    const at = insertionPoint(xml, name, sequence);
    byPosition.set(at, [...(byPosition.get(at) ?? []), ...kept]);
  }
  if (byPosition.size === 0) return undefined;

  let output = xml;
  for (const at of [...byPosition.keys()].sort((left, right) => right - left)) {
    output = `${output.slice(0, at)}${byPosition.get(at)!.join('')}${output.slice(at)}`;
  }
  return output;
}

function mergeContentTypes(
  written: string,
  original: string,
  copied: ReadonlySet<string>,
  present: ReadonlySet<string>,
): string {
  const element = findElement(written, 'Types');
  if (element === undefined) return written;

  const presentKeys = new Set([...present].map(normalizePartKey));
  const copiedKeys = new Set([...copied].map(normalizePartKey));
  const copiedExtension = (extension: string): boolean =>
    [...copiedKeys].some((name) => name.endsWith(`.${extension}`));

  const fileDefaults = childElements(original, 'Default');
  const fileOverrides = childElements(original, 'Override');
  const originalOverrideKeys = new Set(
    fileOverrides
      .map((entry) => attributeOf(entry, 'PartName'))
      .filter((partName): partName is string => partName !== undefined)
      .map(normalizePartKey),
  );

  const keptDefaults: string[] = [];
  const replacements: string[] = [];
  for (const entry of childElements(element.body, 'Default')) {
    const extension = attributeOf(entry, 'Extension')?.toLowerCase();
    const contentType = attributeOf(entry, 'ContentType');
    if (extension === undefined) {
      keptDefaults.push(entry);
      continue;
    }
    const alternative = fileDefaults.find(
      (candidate) =>
        attributeOf(candidate, 'Extension')?.toLowerCase() === extension &&
        attributeOf(candidate, 'ContentType') !== contentType,
    );
    if (alternative !== undefined && copiedExtension(extension)) {
      replacements.push(alternative);
      continue;
    }
    keptDefaults.push(entry);
  }

  const declaresAPart = (entry: string): boolean => {
    const partName = attributeOf(entry, 'PartName');
    return partName === undefined || presentKeys.has(normalizePartKey(partName));
  };

  const keptOverrides = childElements(element.body, 'Override').filter((entry) => {
    if (!declaresAPart(entry)) return false;
    const partName = attributeOf(entry, 'PartName');
    if (partName === undefined) return true;
    const key = normalizePartKey(partName);
    return !(copiedKeys.has(key) && originalOverrideKeys.has(key));
  });

  const declaredExtensions = new Set(
    [...keptDefaults, ...replacements]
      .map((entry) => attributeOf(entry, 'Extension')?.toLowerCase())
      .filter((extension): extension is string => extension !== undefined),
  );
  const declaredPartKeys = new Set(
    keptOverrides
      .map((entry) => attributeOf(entry, 'PartName'))
      .filter((partName): partName is string => partName !== undefined)
      .map(normalizePartKey),
  );

  const added: string[] = [...replacements];
  for (const entry of fileDefaults) {
    const extension = attributeOf(entry, 'Extension')?.toLowerCase();
    if (extension === undefined || declaredExtensions.has(extension)) continue;
    declaredExtensions.add(extension);
    added.push(entry);
  }
  for (const entry of fileOverrides) {
    const partName = attributeOf(entry, 'PartName');
    if (partName === undefined || !declaresAPart(entry)) continue;
    const key = normalizePartKey(partName);
    if (declaredPartKeys.has(key)) continue;
    declaredPartKeys.add(key);
    added.push(entry);
  }

  const replaced =
    keptDefaults.length + replacements.length !== childElements(element.body, 'Default').length ||
    keptOverrides.length !== childElements(element.body, 'Override').length;
  if (added.length === 0 && !replaced) return written;

  return replaceElement(
    written,
    element,
    `<Types${element.attributes}>${keptDefaults.join('')}${added.join('')}${keptOverrides.join('')}</Types>`,
  );
}

/** Copies back the entries the writer cannot produce. */
export function applyPreservedParts(
  archive: Record<string, Uint8Array>,
  parts: PreservedParts,
  contentTypes: string | undefined,
  resolvedWorksheetParts?: ReadonlySet<string>,
): boolean {
  let changed = false;
  const copied = new Set<string>();

  for (const [name, bytes] of parts) {
    if (DROPPED_PARTS.has(name) || isRegeneratedPart(name, resolvedWorksheetParts)) continue;
    copied.add(name);
    archive[name] = bytes;
    changed = true;
  }

  const written = archive['[Content_Types].xml'];
  if (contentTypes !== undefined && written !== undefined) {
    const current = strFromU8(written);
    const merged = mergeContentTypes(current, contentTypes, copied, new Set(Object.keys(archive)));
    if (merged !== current) {
      archive['[Content_Types].xml'] = strToU8(merged);
      changed = true;
    }
  }

  return changed;
}

/** Reads the relationships a part declared. */
export function relationshipsFrom(xml: string, fromPart: string): PreservedRelationshipModel[] {
  return childElements(xml, 'Relationship').map((element) => {
    const rawTarget = attributeOf(element, 'Target');
    const target = rawTarget === undefined ? undefined : decodeText(rawTarget);
    const external = attributeOf(element, 'TargetMode')?.toLowerCase() === 'external';
    const resolved = external || target === undefined ? undefined : resolveTarget(fromPart, target);
    return { element, ...(resolved === undefined ? {} : { partName: resolved }), external };
  });
}

function planRelationships(
  declared: readonly PreservedRelationshipModel[] | undefined,
  preservedParts: PreservedParts,
  prefix: string,
): SheetRelationships | undefined {
  if (declared === undefined) return undefined;

  const restored: RestoredRelationship[] = [];
  const idMap = new Map<string, string>();
  for (const entry of declared) {
    const keepsTarget =
      entry.external ||
      (entry.partName !== undefined &&
        preservedParts.has(entry.partName) &&
        !WRITER_REFERENCED_PARTS.has(entry.partName));
    if (!keepsTarget) continue;
    const id = attributeOf(entry.element, 'Id');
    if (id === undefined) continue;
    const replacement = `${prefix}${restored.length + 1}`;
    idMap.set(id, replacement);
    restored.push({ id: replacement, element: withAttribute(entry.element, 'Id', replacement) });
  }
  return restored.length === 0 ? undefined : { restored, idMap };
}

/** Collects the relationships a copied part needs to stay reachable. */
export function relationshipsPlan(model: WorkbookModel): WorkbookRelationships {
  const plan: WorkbookRelationships = new Map();
  model.sheets.forEach((sheet, index) => {
    const planned = planRelationships(sheet.preservedRelationships, model.preservedParts, 'cfp');
    if (planned !== undefined) plan.set(index, planned);
  });
  return plan;
}

function openableSheet(model: WorkbookModel): number {
  const active = model.sheets[model.activeSheet];
  if (active !== undefined && active.visibility === 'visible') return model.activeSheet;
  const first = model.sheets.findIndex((sheet) => sheet.visibility === 'visible');
  return first < 0 ? 0 : first;
}

/** Collects the `workbook.xml` elements and relationships a model carries. */
export function workbookPartsPlan(model: WorkbookModel): WorkbookParts | undefined {
  const elements = new Map<string, string[]>();
  for (const name of PRESERVED_WORKBOOK_ELEMENTS) {
    if (name === 'bookViews') continue;
    const fragments = (model.preservedWorkbookElements.get(name) ?? []).filter((fragment) => fragment.trim() !== '');
    if (fragments.length > 0) elements.set(name, fragments);
  }
  const relationships = planRelationships(model.preservedWorkbookRelationships, model.preservedParts, 'cfw');
  const bookViews = (model.preservedWorkbookElements.get('bookViews') ?? []).find((fragment) => fragment.trim() !== '');
  const activeSheet = openableSheet(model);
  const namespaces = model.preservedWorkbookNamespaces;
  const hasNamespaces = namespaces !== undefined && Object.keys(namespaces).length > 0;
  if (
    elements.size === 0 &&
    relationships === undefined &&
    bookViews === undefined &&
    activeSheet === 0 &&
    model.activeSheet === 0 &&
    !hasNamespaces
  ) {
    return undefined;
  }
  return {
    elements,
    activeSheet,
    ...(relationships === undefined ? {} : { relationships }),
    ...(bookViews === undefined ? {} : { bookViews }),
    ...(hasNamespaces ? { namespaces } : {}),
  };
}

/** Resolves any relationship-id collision between planned relationships and existing `.rels`. */
export function resolveRelationshipCollisions(
  archive: Record<string, Uint8Array>,
  ownerPart: string,
  planned: SheetRelationships,
  prefix: string,
): SheetRelationships {
  const existing = readRelationships(archive, ownerPart);
  if (existing.length === 0) return planned;
  const used = new Set(existing.map((entry) => entry.id));
  if (!planned.restored.some((entry) => used.has(entry.id))) return planned;

  const synthetic = [...existing];
  const oldToNew = new Map<string, string>();
  const restored: RestoredRelationship[] = [];
  for (const entry of planned.restored) {
    let nextId = entry.id;
    if (used.has(nextId)) {
      nextId = freeRelationshipId(synthetic, prefix);
    }
    used.add(nextId);
    synthetic.push({ id: nextId, type: '', target: '', part: undefined, element: '' });
    oldToNew.set(entry.id, nextId);
    restored.push({
      id: nextId,
      element: nextId === entry.id ? entry.element : withAttribute(entry.element, 'Id', nextId),
    });
  }
  const idMap = new Map<string, string>();
  for (const [original, plannedId] of planned.idMap) {
    idMap.set(original, oldToNew.get(plannedId) ?? plannedId);
  }
  return { restored, idMap };
}

/** Puts the elements and relationships of `workbook.xml` back. */
export function applyWorkbookParts(archive: Record<string, Uint8Array>, plan: WorkbookParts): boolean {
  const part = archive['xl/workbook.xml'];
  if (part === undefined) return false;

  const resolvedRels =
    plan.relationships === undefined
      ? undefined
      : resolveRelationshipCollisions(archive, 'xl/workbook.xml', plan.relationships, 'cfw');

  let changed = false;
  const updated = insertPreservedElements(
    strFromU8(part),
    plan.elements,
    WORKBOOK_SEQUENCE,
    PRESERVED_WORKBOOK_ELEMENTS,
    resolvedRels?.idMap,
  );
  if (updated !== undefined) {
    archive['xl/workbook.xml'] = strToU8(updated);
    changed = true;
  }

  const declared = applyWorkbookNamespaces(strFromU8(archive['xl/workbook.xml']!), plan.namespaces);
  if (declared !== undefined) {
    archive['xl/workbook.xml'] = strToU8(declared);
    changed = true;
  }

  const views = applyBookViews(strFromU8(archive['xl/workbook.xml']!), plan);
  if (views !== undefined) {
    archive['xl/workbook.xml'] = strToU8(views);
    changed = true;
  }

  if (resolvedRels !== undefined) {
    const relsName = 'xl/_rels/workbook.xml.rels';
    const written = archive[relsName];
    if (written === undefined) return changed;
    const added = resolvedRels.restored.map((entry) => entry.element).join('');
    const xml = strFromU8(written);
    const closing = lastClosingTagIndex(xml, 'Relationships');
    if (closing >= 0) {
      archive[relsName] = strToU8(`${xml.slice(0, closing)}${added}${xml.slice(closing)}`);
      changed = true;
    }
  }
  return changed;
}

function applyWorkbookNamespaces(
  xml: string,
  namespaces: Record<string, string> | undefined,
): string | undefined {
  if (namespaces === undefined) return undefined;
  const root = findElement(xml, 'workbook');
  if (root === undefined) return undefined;

  const missing = Object.entries(namespaces).filter(
    ([prefix]) => !root.attributes.includes(`xmlns:${prefix}=`),
  );
  if (missing.length === 0) return undefined;

  const declarations = missing.map(([prefix, uri]) => ` xmlns:${prefix}="${escapeAttribute(uri)}"`).join('');
  return replaceElement(xml, root, `<workbook${root.attributes}${declarations}>${root.body}</workbook>`);
}

/** Reads the namespace declarations a workbook root carried. */
export function readWorkbookNamespaces(xml: string): Record<string, string> {
  const root = findElement(xml, 'workbook');
  if (root === undefined) return {};
  const found: Record<string, string> = {};
  for (const match of root.attributes.matchAll(/xmlns:([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    found[match[1]!] = decodeText(match[2] ?? match[3] ?? '');
  }
  return found;
}

function applyBookViews(xml: string, plan: WorkbookParts): string | undefined {
  const existing = findElement(xml, 'bookViews');
  const source = plan.bookViews ?? (existing === undefined ? undefined : xml.slice(existing.start, existing.end));
  if (source === undefined && plan.activeSheet === 0) return undefined;

  const view = source === undefined ? undefined : childElement(source, 'workbookView');
  const bookViews =
    view === undefined
      ? `<bookViews><workbookView activeTab="${plan.activeSheet}"/></bookViews>`
      : source!.replace(view, withAttribute(view, 'activeTab', String(plan.activeSheet)));

  if (existing !== undefined) return replaceElement(xml, existing, bookViews);
  const at = insertionPoint(xml, 'bookViews', WORKBOOK_SEQUENCE);
  return `${xml.slice(0, at)}${bookViews}${xml.slice(at)}`;
}

/** Restores the relationships of the worksheets that need them. */
export function applyRelationships(
  archive: Record<string, Uint8Array>,
  plan: WorkbookRelationships,
  partPaths: readonly (string | undefined)[],
): boolean {
  let patched = false;
  for (const [sheetIndex, relationships] of plan) {
    const sheetPart = partPaths[sheetIndex];
    if (sheetPart === undefined) continue;

    const relsName = relationshipsPartOf(sheetPart);
    const written = archive[relsName];
    const added = relationships.restored.map((entry) => entry.element).join('');
    if (written === undefined) {
      archive[relsName] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
          `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${added}</Relationships>`,
      );
    } else {
      const xml = strFromU8(written);
      const closing = lastClosingTagIndex(xml, 'Relationships');
      if (closing < 0) continue;
      archive[relsName] = strToU8(`${xml.slice(0, closing)}${added}${xml.slice(closing)}`);
    }
    patched = true;
  }
  return patched;
}
