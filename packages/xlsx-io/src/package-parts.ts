/**
 * Package plumbing shared by the modules that write parts after the hybrid
 * patch: tables, comments, drawings.
 *
 * Charts and pivots carry their own private copies of some of these helpers,
 * from before there was a second user. Anything new goes through here.
 *
 * It also holds the **CellForge stamp**: an `extLst` entry written into the
 * parts this application generates. A part is lifted into the model only when it
 * carries the stamp *and* re-serializes byte for byte; everything else — what
 * Excel, LibreOffice or another tool wrote — stays in the archive and is written
 * back unchanged.
 */

import { strFromU8, strToU8 } from 'fflate';
import type { WorkbookModel } from '@cellforge/model';

import { WORKSHEET_SEQUENCE } from './ooxml.js';
import { assertXmlBudget, attributeOf, childElements } from './xml-text.js';

export const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const NS_XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

/** Extension URI that marks a part as written by CellForge. */
export const CELLFORGE_EXT_URI = '{43656C6C-466F-7267-6500-000000000001}';
/** Namespace of the stamp element. */
export const CELLFORGE_NS = 'urn:cellforge:stamp:1';

/**
 * Spreadsheet-namespace `extLst` carrying the stamp (tables, comments).
 *
 * @returns The element.
 */
export function mainStamp(): string {
  return `<extLst><ext uri="${CELLFORGE_EXT_URI}" xmlns:cf="${CELLFORGE_NS}"><cf:stamp/></ext></extLst>`;
}

/**
 * DrawingML `extLst` carrying the stamp (`cNvPr` of pictures and shapes).
 *
 * @returns The element.
 */
export function drawingStamp(): string {
  return `<a:extLst><a:ext uri="${CELLFORGE_EXT_URI}"><cf:stamp xmlns:cf="${CELLFORGE_NS}"/></a:ext></a:extLst>`;
}

/**
 * Tells whether a fragment carries the stamp.
 *
 * @param xml Part or fragment.
 * @returns `true` when it was written by this application.
 */
export function hasStamp(xml: string): boolean {
  return xml.includes(CELLFORGE_EXT_URI);
}

/**
 * Escapes a value for a double-quoted attribute.
 *
 * Control characters other than tab are dropped: XML 1.0 cannot carry them and
 * a part that cannot be parsed would take the whole workbook with it.
 *
 * @param value Raw text.
 * @returns Escaped text.
 */
export function escapeAttr(value: string): string {
  return stripControl(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\n/g, '&#10;')
    .replace(/\r/g, '&#13;')
    .replace(/\t/g, '&#9;');
}

/**
 * Escapes element text.
 *
 * @param value Raw text.
 * @returns Escaped text.
 */
export function escapeBody(value: string): string {
  return stripControl(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/**
 * Removes characters XML 1.0 forbids.
 *
 * @param value Raw text.
 * @returns The text without them.
 */
function stripControl(value: string): string {
  // eslint-disable-next-line no-control-regex
  return value.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '');
}

/**
 * Escapes text for use inside a regular expression.
 *
 * @param value Raw text.
 * @returns Escaped text.
 */
export function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/**
 * Names the relationships part that belongs to a part.
 *
 * @param partName Archive entry name.
 * @returns The `_rels` entry name.
 */
export function relationshipsPartOf(partName: string): string {
  const slash = partName.lastIndexOf('/');
  return `${partName.slice(0, slash)}/_rels/${partName.slice(slash + 1)}.rels`;
}

/**
 * Resolves a relationship target against the part that declared it.
 *
 * @param fromPart Declaring part.
 * @param target Target as stated.
 * @returns The archive entry name, or `undefined` for an external target.
 */
export function resolveTarget(fromPart: string, target: string): string | undefined {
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

/**
 * Builds a relative target from one part to another.
 *
 * @param fromPart Part that holds the relationship.
 * @param toPart Part it points at.
 * @returns A path such as `../tables/table1.xml`.
 */
export function relativeTarget(fromPart: string, toPart: string): string {
  const from = fromPart.split('/').slice(0, -1);
  const to = toPart.split('/');
  let shared = 0;
  while (shared < from.length && shared < to.length - 1 && from[shared] === to[shared]) shared += 1;
  return [...from.slice(shared).map(() => '..'), ...to.slice(shared)].join('/');
}

/** One relationship read from a `.rels` part. */
export interface PartRelationship {
  id: string;
  type: string;
  target: string;
  /** Archive entry the target resolves to; `undefined` when external. */
  part: string | undefined;
  /** The element as written. */
  element: string;
}

/**
 * Lists the relationships of a part in an archive.
 *
 * @param archive Package entries.
 * @param ownerPart Part whose relationships to read.
 * @returns One entry per relationship.
 */
export function readRelationships(archive: Record<string, Uint8Array>, ownerPart: string): PartRelationship[] {
  const bytes = archive[relationshipsPartOf(ownerPart)];
  if (bytes === undefined) return [];
  const result: PartRelationship[] = [];
  for (const element of childElements(strFromU8(bytes), 'Relationship')) {
    const id = attributeOf(element, 'Id');
    const type = attributeOf(element, 'Type');
    const target = attributeOf(element, 'Target');
    if (id === undefined || type === undefined || target === undefined) continue;
    const external = attributeOf(element, 'TargetMode') === 'External';
    const part = external ? undefined : resolveTarget(ownerPart, target);
    result.push({ id, type, target, part, element });
  }
  return result;
}

/**
 * Adds a relationship to a part, creating its `.rels` when needed.
 *
 * @param archive Package entries, edited in place.
 * @param ownerPart Part that owns the relationship.
 * @param relationship Id, type and target to add.
 */
export function addRelationship(
  archive: Record<string, Uint8Array>,
  ownerPart: string,
  relationship: { id: string; type: string; target: string },
): void {
  const name = relationshipsPartOf(ownerPart);
  const element = `<Relationship Id="${relationship.id}" Type="${relationship.type}" Target="${escapeAttr(relationship.target)}"/>`;
  const existing = archive[name];
  if (existing === undefined) {
    archive[name] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}">${element}</Relationships>`,
    );
    return;
  }
  const xml = strFromU8(existing);
  const end = xml.lastIndexOf('</Relationships>');
  archive[name] = strToU8(
    end < 0
      ? `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}">${element}</Relationships>`
      : `${xml.slice(0, end)}${element}${xml.slice(end)}`,
  );
}

/**
 * Finds an unused relationship id with a given prefix.
 *
 * @param relationships Relationships already in the part.
 * @param prefix Id prefix.
 * @returns `prefix` followed by the first free number.
 */
export function freeRelationshipId(relationships: readonly PartRelationship[], prefix: string): string {
  const used = new Set(relationships.map((entry) => entry.id));
  let index = 1;
  while (used.has(`${prefix}${index}`)) index += 1;
  return `${prefix}${index}`;
}

/**
 * Declares a part's content type with an `Override`.
 *
 * @param archive Package entries, edited in place.
 * @param partName Archive entry name.
 * @param contentType Content type to declare.
 */
export function ensureContentType(archive: Record<string, Uint8Array>, partName: string, contentType: string): void {
  const name = '[Content_Types].xml';
  const bytes = archive[name];
  if (bytes === undefined) return;
  const xml = strFromU8(bytes);
  const partPath = `/${partName}`;
  if (xml.includes(`PartName="${partPath}"`)) return;
  const closing = xml.lastIndexOf('</Types>');
  if (closing < 0) return;
  archive[name] = strToU8(
    `${xml.slice(0, closing)}<Override PartName="${partPath}" ContentType="${contentType}"/>${xml.slice(closing)}`,
  );
}

/**
 * Declares a content type for an extension with a `Default`.
 *
 * @param archive Package entries, edited in place.
 * @param extension Extension without its dot.
 * @param contentType Content type to declare.
 */
export function ensureDefaultContentType(
  archive: Record<string, Uint8Array>,
  extension: string,
  contentType: string,
): void {
  const name = '[Content_Types].xml';
  const bytes = archive[name];
  if (bytes === undefined) return;
  const xml = strFromU8(bytes);
  const declared = childElements(xml, 'Default').some(
    (entry) => attributeOf(entry, 'Extension')?.toLowerCase() === extension.toLowerCase(),
  );
  if (declared) return;
  const closing = xml.lastIndexOf('</Types>');
  if (closing < 0) return;
  // Defaults come first in practice; Excel accepts either order, but keeping
  // them ahead of the overrides is what every writer does.
  const firstOverride = xml.search(/<Override\b/);
  const at = firstOverride < 0 ? closing : firstOverride;
  archive[name] = strToU8(
    `${xml.slice(0, at)}<Default Extension="${extension}" ContentType="${contentType}"/>${xml.slice(at)}`,
  );
}

/**
 * Drops a part's `Override` from the content types the model carries.
 *
 * @param model Workbook whose preserved content types are edited.
 * @param partName Archive entry name.
 */
export function stripContentType(model: WorkbookModel, partName: string): void {
  const types = model.preservedContentTypes;
  if (types === undefined) return;
  const next = types.replace(
    new RegExp(`<Override\\b[^>]*PartName="/${escapeRegExp(partName.replace(/^\/+/, ''))}"[^>]*/>`, 'g'),
    '',
  );
  if (next !== types) model.preservedContentTypes = next;
}

/**
 * Lists worksheet parts in workbook order.
 *
 * @param archive Package entries.
 * @returns One entry name per sheet, in tab order.
 */
export function sheetPartPaths(archive: Record<string, Uint8Array>): (string | undefined)[] {
  const workbook = archive['xl/workbook.xml'];
  const rels = archive['xl/_rels/workbook.xml.rels'];
  if (workbook === undefined || rels === undefined) return [];
  const targets = new Map<string, string>();
  for (const rel of childElements(strFromU8(rels), 'Relationship')) {
    const id = attributeOf(rel, 'Id');
    const target = attributeOf(rel, 'Target');
    if (id !== undefined && target !== undefined) targets.set(id, target);
  }
  const paths: (string | undefined)[] = [];
  for (const sheet of childElements(strFromU8(workbook), 'sheet')) {
    const id = attributeOf(sheet, 'r:id') ?? attributeOf(sheet, 'id');
    const target = id === undefined ? undefined : targets.get(id);
    paths.push(target === undefined ? undefined : resolveTarget('xl/workbook.xml', target));
  }
  return paths;
}

/**
 * Finds the next free index for a numbered part.
 *
 * @param names Entry names already taken.
 * @param pattern Pattern with one capture group for the index.
 * @returns One more than the highest index in use.
 */
export function nextIndex(names: Iterable<string>, pattern: RegExp): number {
  let max = 0;
  for (const name of names) {
    const match = pattern.exec(name);
    if (match !== null) max = Math.max(max, Number(match[1]));
  }
  return max + 1;
}

/** One direct child of a worksheet root. */
export interface WorksheetChild {
  /** Local name. */
  name: string;
  start: number;
  end: number;
}

/**
 * Lists the direct children of the worksheet root.
 *
 * A depth-aware scan: a flat search by name finds the `extLst` nested inside a
 * conditional format as readily as the one the worksheet states, and inserting
 * before the wrong one corrupts the sheet.
 *
 * @param xml Worksheet part.
 * @returns The children in document order.
 */
export function worksheetChildren(xml: string): WorksheetChild[] {
  assertXmlBudget(xml);
  const token = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(\/?)([\w:.-]+)((?:"[^"]*"|'[^']*'|[^'">])*?)(\/?)>/g;
  const children: WorksheetChild[] = [];
  let depth = 0;
  let current: { name: string; start: number } | undefined;
  for (let match = token.exec(xml); match !== null; match = token.exec(xml)) {
    if (match[2] === undefined) continue;
    const closing = match[1] === '/';
    const selfClosing = match[4] === '/';
    const local = match[2].slice(match[2].indexOf(':') + 1);
    if (closing) {
      depth -= 1;
      if (depth === 1 && current !== undefined) {
        children.push({ name: current.name, start: current.start, end: match.index + match[0].length });
        current = undefined;
      }
      continue;
    }
    if (depth === 1) {
      if (selfClosing) children.push({ name: local, start: match.index, end: match.index + match[0].length });
      else current = { name: local, start: match.index };
    }
    if (!selfClosing) depth += 1;
  }
  return children;
}

/**
 * Removes every direct child of the worksheet root with a given name.
 *
 * @param xml Worksheet part.
 * @param name Local name.
 * @returns The edited part.
 */
export function removeWorksheetChildren(xml: string, name: string): string {
  const targets = worksheetChildren(xml).filter((child) => child.name === name);
  let output = xml;
  for (const child of targets.reverse()) output = output.slice(0, child.start) + output.slice(child.end);
  return output;
}

/**
 * Inserts an element where `CT_Worksheet` says it belongs.
 *
 * Before the first child that must come after it, otherwise last. Appending at
 * the end — which the older writers do — produces a sheet Excel refuses as soon
 * as an `extLst` or a `tableParts` is already there.
 *
 * @param xml Worksheet part.
 * @param name Local name of the element to insert.
 * @param fragment The element.
 * @returns The edited part.
 */
export function insertWorksheetChild(xml: string, name: string, fragment: string): string {
  const position = WORKSHEET_SEQUENCE.indexOf(name);
  const children = worksheetChildren(xml);
  const later = children.find((child) => WORKSHEET_SEQUENCE.indexOf(child.name) > position);
  if (later !== undefined) return `${xml.slice(0, later.start)}${fragment}${xml.slice(later.start)}`;
  const closing = xml.lastIndexOf('</');
  const at = closing < 0 ? xml.length : closing;
  return `${xml.slice(0, at)}${fragment}${xml.slice(at)}`;
}

/**
 * Declares a namespace on the worksheet root when it is missing.
 *
 * @param xml Worksheet part.
 * @param prefix Prefix to declare.
 * @param uri Namespace URI.
 * @returns The edited part.
 */
export function ensureRootNamespace(xml: string, prefix: string, uri: string): string {
  const root = /<(\w+:)?worksheet\b([^>]*)>/.exec(xml);
  if (root === null || new RegExp(`\\bxmlns:${prefix}=`).test(root[2] ?? '')) return xml;
  const at = root.index + `<${root[1] ?? ''}worksheet`.length;
  return `${xml.slice(0, at)} xmlns:${prefix}="${uri}"${xml.slice(at)}`;
}

/**
 * Tells whether a preserved relationship part still names an archive entry.
 *
 * @param parts Entries carried verbatim.
 * @param target Entry name to look for.
 * @param except Relationship parts to ignore.
 * @returns `true` when some carried relationship points at `target`.
 */
export function isTargeted(parts: ReadonlyMap<string, Uint8Array>, target: string, except: ReadonlySet<string>): boolean {
  for (const [name, bytes] of parts) {
    if (!name.endsWith('.rels') || except.has(name)) continue;
    const owner = name.replace(/\/_rels\/([^/]+)\.rels$/, '/$1');
    for (const rel of childElements(strFromU8(bytes), 'Relationship')) {
      const value = attributeOf(rel, 'Target');
      if (value !== undefined && attributeOf(rel, 'TargetMode') !== 'External' && resolveTarget(owner, value) === target) {
        return true;
      }
    }
  }
  return false;
}
