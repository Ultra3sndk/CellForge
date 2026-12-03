/**
 * Document core properties (`docProps/core.xml`) and workbook calculation flags (`<calcPr>`).
 */

import type { DocumentPropsModel, WorkbookModel } from '@cellforge/model';
import { strFromU8, strToU8 } from 'fflate';

import { PREFIX, WORKBOOK_SEQUENCE, insertionPoint, lastClosingTagIndex } from './ooxml-shared.js';
import { decodeText, escapeText, findElement, replaceElement } from './xml-text.js';

/** The elements the document properties live in, in the order the schema declares. */
const CORE_PROPERTY_ELEMENTS: readonly {
  field: keyof DocumentPropsModel;
  local: string;
  qualified: string;
  attributes?: string;
}[] = [
  { field: 'created', local: 'created', qualified: 'dcterms:created', attributes: ' xsi:type="dcterms:W3CDTF"' },
  { field: 'creator', local: 'creator', qualified: 'dc:creator' },
  { field: 'description', local: 'description', qualified: 'dc:description' },
  { field: 'keywords', local: 'keywords', qualified: 'cp:keywords' },
  { field: 'lastModifiedBy', local: 'lastModifiedBy', qualified: 'cp:lastModifiedBy' },
  { field: 'modified', local: 'modified', qualified: 'dcterms:modified', attributes: ' xsi:type="dcterms:W3CDTF"' },
  { field: 'subject', local: 'subject', qualified: 'dc:subject' },
  { field: 'title', local: 'title', qualified: 'dc:title' },
];

/** Standard core-properties namespaces ensured on `<cp:coreProperties>` when referenced. */
const CORE_PROPERTY_NAMESPACES: Readonly<Record<string, string>> = {
  cp: 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
  dc: 'http://purl.org/dc/elements/1.1/',
  dcterms: 'http://purl.org/dc/terms/',
  xsi: 'http://www.w3.org/2001/XMLSchema-instance',
};

/**
 * Reads the document properties the library leaves behind.
 */
export function readCoreProperties(model: WorkbookModel, xml: string): void {
  const assign = (field: keyof DocumentPropsModel, local: string): void => {
    const element = new RegExp(`<${PREFIX}${local}\\b[^>]*>([\\s\\S]*?)</${PREFIX}${local}\\s*>`).exec(xml);
    const value = element?.[1];
    if (value !== undefined && value !== '') model.props[field] = decodeText(value);
  };
  assign('created', 'created');
  assign('creator', 'creator');
  assign('description', 'description');
  assign('keywords', 'keywords');
  assign('lastModifiedBy', 'lastModifiedBy');
  assign('modified', 'modified');
  assign('subject', 'subject');
  assign('title', 'title');
}

/**
 * Writes the document properties a model states.
 */
export function applyCoreProperties(
  archive: Record<string, Uint8Array>,
  props: DocumentPropsModel | undefined,
): boolean {
  if (props === undefined) return false;
  const part = archive['docProps/core.xml'];
  if (part === undefined) return false;

  const xml = strFromU8(part);
  const root = findElement(xml, 'coreProperties');
  if (root === undefined) return false;
  const prefix = /<(\w+):coreProperties\b/.exec(xml)?.[1];
  const tag = prefix === undefined ? 'coreProperties' : `${prefix}:coreProperties`;

  let body = root.body;
  let rootAttributes = root.attributes;
  const neededPrefixes = new Set<string>();
  let changed = false;
  for (const { field, local, qualified, attributes } of CORE_PROPERTY_ELEMENTS) {
    const value = props[field];
    if (value === undefined || value === '') continue;

    const existing = findElement(body, local);
    if (existing !== undefined) {
      if (decodeText(existing.body) === value) continue;
      const colon = qualified.indexOf(':');
      if (colon > 0) neededPrefixes.add(qualified.slice(0, colon));
      if (attributes !== undefined && attributes.includes('xsi:')) neededPrefixes.add('xsi');
      const element = `<${qualified}${attributes ?? ''}>${escapeText(value)}</${qualified}>`;
      body = replaceElement(body, existing, element);
      changed = true;
      continue;
    }

    const colon = qualified.indexOf(':');
    if (colon > 0) neededPrefixes.add(qualified.slice(0, colon));
    if (attributes !== undefined && attributes.includes('xsi:')) neededPrefixes.add('xsi');
    const element = `<${qualified}${attributes ?? ''}>${escapeText(value)}</${qualified}>`;
    const at = corePropertyInsertionPoint(body, local);
    body = `${body.slice(0, at)}${element}${body.slice(at)}`;
    changed = true;
  }

  for (const nsPrefix of neededPrefixes) {
    const uri = CORE_PROPERTY_NAMESPACES[nsPrefix];
    if (uri === undefined) continue;
    if (!new RegExp(`\\bxmlns:${nsPrefix}\\s*=`).test(rootAttributes)) {
      rootAttributes = `${rootAttributes} xmlns:${nsPrefix}="${uri}"`;
      changed = true;
    }
  }

  if (!changed) return false;
  archive['docProps/core.xml'] = strToU8(replaceElement(xml, root, `<${tag}${rootAttributes}>${body}</${tag}>`));
  return true;
}

/**
 * Finds where a property belongs among the ones a part already states using
 * deterministic ASCII ordering (independent of host locale).
 */
function corePropertyInsertionPoint(body: string, local: string): number {
  const localLower = local.toLowerCase();
  for (const match of body.matchAll(new RegExp(`<${PREFIX}([\\w]+)[\\s/>]`, 'g'))) {
    const name = match[1];
    if (name !== undefined && name.toLowerCase() > localLower) return match.index;
  }
  return body.length;
}

/**
 * Asks every reader to recompute formulas on load by placing `<calcPr>` at its
 * schema-valid `CT_Workbook` position when absent.
 */
export function forceFullCalculation(archive: Record<string, Uint8Array>): boolean {
  const part = archive['xl/workbook.xml'];
  if (part === undefined) return false;
  const xml = strFromU8(part);
  if (findElement(xml, 'calcPr') !== undefined) return false;

  const closing = lastClosingTagIndex(xml, 'workbook');
  if (closing < 0) return false;
  const at = insertionPoint(xml, 'calcPr', WORKBOOK_SEQUENCE);
  archive['xl/workbook.xml'] = strToU8(
    `${xml.slice(0, at)}<calcPr calcId="0" fullCalcOnLoad="1"/>${xml.slice(at)}`,
  );
  return true;
}
