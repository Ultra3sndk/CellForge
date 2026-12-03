/**
 * Shared constants and low-level XML / archive helpers for the OOXML hybrid layer.
 */

import { partsToSerial } from '@cellforge/model';
import { strFromU8, strToU8 } from 'fflate';

import { XML_PREFIX, assertXmlBudget, attributeOf, decodeText, directChildren, withAttribute } from './xml-text.js';

/** Namespace prefixes Excel and the writer may use are both accepted. */
export const PREFIX = XML_PREFIX;

/** Relationship type for worksheet hyperlinks. */
export const REL_HYPERLINK = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

/**
 * Order `CT_Font` declares its children in.
 *
 * A `<font>` is a sequence, not a bag: Excel accepts a tolerant order, but a
 * rebuilt font is written in the declared one so the file stays valid for
 * stricter readers as well.
 */
export const FONT_CHILD_ORDER = ['vertalign', 'sz', 'color', 'name', 'family', 'charset', 'scheme'];

/** Attributes that say "explicitly absent", which Excel writes as `val="0"`. */
export const FALSY_VALUES = new Set(['0', 'false', 'none']);

/**
 * Attributes of `<sheetView>` this application writes from the model.
 *
 * `workbookViewId` and `tabSelected` are on the list although no field carries
 * them: the library writes them, from the workbook's own state, and a copy kept
 * from the file would contradict it.
 */
export const NAMED_VIEW_ATTRIBUTES = new Set([
  'showGridLines',
  'zoomScale',
  'rightToLeft',
  'showZeros',
  'showFormulas',
  'showRowColHeaders',
  'view',
  'zoomScaleNormal',
  'workbookViewId',
  'tabSelected',
]);

/** Border sides in the order `CT_Border` declares them. */
export const BORDER_SIDES = ['left', 'right', 'top', 'bottom', 'diagonal'] as const;

/** Border styles the library carries on its own. */
export const LIBRARY_BORDER_STYLES = new Set(['thin', 'medium']);

/** Horizontal alignments the library carries on its own. */
export const LIBRARY_HORIZONTAL = new Set(['left', 'center', 'right']);

/** Vertical alignments the library carries on its own. */
export const LIBRARY_VERTICAL = new Set(['top', 'middle', 'bottom']);

/**
 * Worksheet elements this layer keeps verbatim.
 *
 * Elements the writer produces from the model are absent from this list:
 * `dimension`, `sheetViews`, `sheetFormatPr`, `cols`, `sheetData`, `mergeCells`
 * and `autoFilter`. They are declared in the order `CT_Worksheet` requires,
 * which is also the order they are written in.
 */
export const PRESERVED_ELEMENTS = [
  'sheetPr',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
] as const;

/** Workbook elements this layer keeps verbatim. */
export const PRESERVED_WORKBOOK_ELEMENTS = [
  'fileVersion',
  'fileSharing',
  'workbookProtection',
  'bookViews',
  'functionGroups',
  'externalReferences',
  'oleSize',
  'customWorkbookViews',
  'pivotCaches',
  'smartTagPr',
  'smartTagTypes',
  'webPublishing',
  'fileRecoveryPr',
  'webPublishObjects',
  'extLst',
] as const;

/** Child sequence of `CT_Workbook`, used to place a kept element back. */
export const WORKBOOK_SEQUENCE = [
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

/** Style parts this layer keeps verbatim. */
export const PRESERVED_STYLE_ELEMENTS = ['dxfs', 'tableStyles'] as const;

/** Child sequence of `CT_Styles`, used to put a kept part back where it belongs. */
export const STYLES_SEQUENCE = [
  'numFmts',
  'fonts',
  'fills',
  'borders',
  'cellStyleXfs',
  'cellXfs',
  'cellStyles',
  'dxfs',
  'tableStyles',
  'colors',
  'extLst',
];

/** Maximum dense row index passed directly to `xlsx-format`'s `!rows`; higher rows are patched in XML. */
export const MAX_DENSE_ROW_INDEX = 10_000;

/** The opening tag of a rich-text run's properties. */
export const RICH_RUN_OPENING = /<(?:\w+:)?rPr\b/;

/**
 * Archive entries dropped on purpose rather than copied.
 *
 * `calcChain.xml` caches formula dependency order (invalidated by edits).
 * `vbaProject.bin`, `vbaData.xml`, and `vbaProjectSignature.bin` belong to
 * macro-enabled `.xlsm` packages, whereas this writer emits macro-free `.xlsx`.
 */
export const DROPPED_PARTS = new Set([
  'xl/calcChain.xml',
  'xl/vbaProject.bin',
  'xl/vbaData.xml',
  'xl/vbaProjectSignature.bin',
]);

/** Parts the writer already declares a relationship to. */
export const WRITER_REFERENCED_PARTS = new Set([
  'xl/styles.xml',
  'xl/sharedStrings.xml',
  'xl/theme/theme1.xml',
  'xl/metadata.xml',
  'xl/workbook.xml',
]);

/** Where a rich text run can live: shared strings, and inline strings. */
export function richTextParts(archive: Record<string, Uint8Array>): string[] {
  return Object.keys(archive).filter(
    (name) => name === 'xl/sharedStrings.xml' || /^xl\/worksheets\/[^/]+\.xml$/.test(name),
  );
}

/** Finds the closing `>` of an XML tag starting at `from`, ignoring `>` inside quotes. */
export function findTagEnd(xml: string, from: number): number {
  let quote = 0;
  for (let index = from; index < xml.length; index += 1) {
    const ch = xml.charCodeAt(index);
    if (quote !== 0) {
      if (ch === quote) quote = 0;
    } else if (ch === 34 || ch === 39) {
      quote = ch;
    } else if (ch === 62) {
      return index;
    }
  }
  return -1;
}

/** Finds the last closing tag matching `localName` (with any optional prefix). */
export function lastClosingTagIndex(xml: string, localName: string): number {
  const pattern = new RegExp(`</(?:\\w+:)?${localName}\\s*>`, 'g');
  let last = -1;
  for (let match = pattern.exec(xml); match !== null; match = pattern.exec(xml)) {
    last = match.index;
  }
  return last;
}

/** Reads a boolean attribute, telling "absent" from "false". */
export function booleanAttributeOf(xml: string, name: string): boolean | undefined {
  const value = attributeOf(xml, name);
  return value === undefined ? undefined : !FALSY_VALUES.has(value.toLowerCase());
}

/** Reports whether an element says nothing but the tab colour the model carries. */
export function repeatsTabColor(fragment: string, name: string, tabColor: string | undefined): boolean {
  if (name !== 'sheetPr' || tabColor === undefined) return false;
  const inner = fragment
    .replace(new RegExp(`^<${PREFIX}sheetPr\\b[^>]*>`), '')
    .replace(new RegExp(`</${PREFIX}sheetPr\\s*>$`), '')
    .trim();
  return inner === '' || /^<tabColor\b[^>]*\/?>$/.test(inner);
}

/**
 * Finds where an element belongs among the direct children of a part using a
 * depth-aware scan (never misled by nested descendants of the same name).
 */
export function insertionPoint(xml: string, name: string, sequence: readonly string[]): number {
  const position = sequence.indexOf(name);
  if (position >= 0) {
    const children = directChildren(xml);
    const later = children.find((child) => {
      const childPosition = sequence.indexOf(child.name);
      return childPosition > position;
    });
    if (later !== undefined) return later.start;
  }
  const closing = xml.lastIndexOf('</');
  return closing < 0 ? xml.length : closing;
}

/**
 * Rewrites the style reference of the cells a plan names.
 *
 * The style table only ever grows at the end, so a cell is repointed instead of
 * the format it used being edited: every cell that did not ask for the new
 * properties keeps the index the library gave it.
 */
export function repointStyles<T>(
  archive: Record<string, Uint8Array>,
  partName: string | undefined,
  cells: Map<string, T>,
  target: (styleIndex: number, value: T) => number | undefined,
): boolean {
  if (partName === undefined) return false;
  const part = archive[partName];
  if (part === undefined) return false;

  const xml = strFromU8(part);
  assertXmlBudget(xml, partName);
  const tagPattern = /<(?:\w+:)?c(?=[\s/>])/g;
  let output = '';
  let lastIndex = 0;
  let changed = false;

  for (let match = tagPattern.exec(xml); match !== null; match = tagPattern.exec(xml)) {
    const openingEnd = findTagEnd(xml, tagPattern.lastIndex);
    if (openingEnd < 0) break;
    tagPattern.lastIndex = openingEnd + 1;
    const opening = xml.slice(match.index, openingEnd + 1);
    const reference = attributeOf(opening, 'r');
    if (reference === undefined) continue;
    const value = cells.get(reference.toUpperCase());
    if (value === undefined) continue;

    // A cell the writer left unstyled refers to the default format, index 0.
    const current = attributeOf(opening, 's');
    const id = target(current === undefined ? 0 : Number(current), value);
    if (id === undefined) continue;

    changed = true;
    const replaced = withAttribute(opening, 's', String(id));
    output += xml.slice(lastIndex, match.index) + replaced;
    lastIndex = openingEnd + 1;
  }

  if (!changed) return false;
  archive[partName] = strToU8(output + xml.slice(lastIndex));
  return true;
}

/**
 * Reads the namespace declarations a part's root element carried, tolerating
 * a UTF-8 BOM, XML declarations, comments, and DOCTYPE prologs before the root.
 */
export function readPartNamespaces(xml: string): Record<string, string> {
  let content = xml.replace(/^\uFEFF/, '').trimStart();
  let advanced = true;
  while (advanced) {
    advanced = false;
    if (content.startsWith('<?')) {
      const end = content.indexOf('?>');
      if (end >= 0) {
        content = content.slice(end + 2).trimStart();
        advanced = true;
      }
    } else if (content.startsWith('<!--')) {
      const end = content.indexOf('-->');
      if (end >= 0) {
        content = content.slice(end + 3).trimStart();
        advanced = true;
      }
    } else if (content.startsWith('<!')) {
      const end = findTagEnd(content, 2);
      if (end >= 0) {
        content = content.slice(end + 1).trimStart();
        advanced = true;
      }
    }
  }
  const opening = /^<([\w:.-]+)([^>]*)>/.exec(content);
  if (opening === null) return {};
  const found: Record<string, string> = {};
  for (const match of opening[2]!.matchAll(/xmlns:([\w.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    found[match[1]!] = decodeText(match[2] ?? match[3] ?? '');
  }
  return found;
}

/** Reports whether the writer produces an entry again. */
export function isRegeneratedPart(name: string, resolvedWorksheetParts?: ReadonlySet<string>): boolean {
  if (resolvedWorksheetParts?.has(name) === true) return true;
  return (
    name === '[Content_Types].xml' ||
    name === '_rels/.rels' ||
    name === 'xl/workbook.xml' ||
    name === 'xl/_rels/workbook.xml.rels' ||
    name === 'xl/styles.xml' ||
    name === 'xl/sharedStrings.xml' ||
    name === 'xl/metadata.xml' ||
    name === 'docProps/app.xml' ||
    /^xl\/worksheets\/sheet\d+\.xml$/.test(name) ||
    /^xl\/worksheets\/_rels\/sheet\d+\.xml\.rels$/.test(name)
  );
}

/**
 * Normalizes a `[Content_Types].xml` `PartName` or archive entry path for
 * case-insensitive, percent-decoded comparison.
 */
export function normalizePartKey(name: string): string {
  const stripped = name.replace(/^\/+/, '');
  let decoded = stripped;
  try {
    decoded = decodeURIComponent(stripped);
  } catch {
    // Keep as-is on malformed percent sequences.
  }
  return decoded.toLowerCase();
}

/**
 * Parses an OOXML ISO-8601 date/time cell value (`<c t="d"><v>...</v></c>`)
 * directly into a serial number without local timezone conversion.
 */
export function serialFromIsoDate(raw: string, dateSystem: '1900' | '1904'): number | undefined {
  const match =
    /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/.exec(
      raw.trim(),
    );
  if (match === null) return undefined;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  let serial: number;
  try {
    serial = partsToSerial({ year, month, day }, dateSystem);
  } catch {
    return undefined;
  }
  if (match[4] === undefined) return serial;
  const hours = Number(match[4]);
  const minutes = Number(match[5] ?? '0');
  const seconds = Number(match[6] ?? '0');
  const fractionText = match[7];
  const milliseconds = fractionText === undefined ? 0 : Number(`0.${fractionText}`) * 1000;
  if (hours > 23 || minutes > 59 || seconds > 59) return undefined;
  const timeFraction = (hours * 3600 + minutes * 60 + seconds + milliseconds / 1000) / 86_400;
  return serial + timeFraction;
}
