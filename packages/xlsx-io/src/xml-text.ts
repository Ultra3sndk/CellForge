/**
 * Small XML text helpers used by the OOXML surgery layer.
 *
 * The warehouse still walks parts with regular expressions (inherited from
 * `xlsx-format` and the home-made patches). This module concentrates the shared
 * scanners and two ReDoS mitigations that do not wait for a full DOM parser:
 *
 * - every part is refused above {@link MAX_XML_PART_CHARS} before a regex runs;
 * - attribute lookup is a linear `indexOf` scan, not a capturing regex.
 *
 * Classic XXE stays unlikely (no DOM, no external entities). A real XML parser
 * without entity expansion remains the phase-4 follow-up (audit S11).
 */

import { ArchiveLimitError } from './archive.js';

/** Namespace prefixes Excel and the writer may use are both accepted. */
export const XML_PREFIX = '(?:\\w+:)?';

/**
 * Largest XML part accepted as text, in characters (32 MiB).
 *
 * Absolute ZIP ceilings already bound expanded bytes; this second tripwire stops
 * a single hostile part from feeding a catastrophic regex after decompression.
 */
export const MAX_XML_PART_CHARS = 32 * 1024 * 1024;

/**
 * Refuses an XML string that is too large to walk with the regex helpers.
 *
 * @param xml Part text.
 * @param label Name used in the error message.
 * @throws {ArchiveLimitError} When the part exceeds {@link MAX_XML_PART_CHARS}.
 */
export function assertXmlBudget(xml: string, label = 'XML part'): void {
  if (xml.length > MAX_XML_PART_CHARS) {
    throw new ArchiveLimitError(
      `${label} is ${String(xml.length)} characters; the limit is ${String(MAX_XML_PART_CHARS)}`,
    );
  }
}

/**
 * Locates one element and returns its bounds, attributes, and body.
 *
 * @param xml Document to search.
 * @param tag Local name of the element, without its namespace prefix.
 * @returns The element description, or `undefined` when it is absent.
 */
export function findElement(
  xml: string,
  tag: string,
): { start: number; end: number; attributes: string; body: string } | undefined {
  assertXmlBudget(xml);
  const opening = new RegExp(`<${XML_PREFIX}${tag}\\b([^>]*?)(/?)>`, 'g').exec(xml);
  if (opening === null) return undefined;
  const afterOpening = opening.index + opening[0].length;
  if (opening[2] === '/') {
    return { start: opening.index, end: afterOpening, attributes: opening[1] ?? '', body: '' };
  }
  const closing = new RegExp(`</${XML_PREFIX}${tag}\\s*>`, 'g');
  closing.lastIndex = afterOpening;
  const close = closing.exec(xml);
  if (close === null) return undefined;
  return {
    start: opening.index,
    end: close.index + close[0].length,
    attributes: opening[1] ?? '',
    body: xml.slice(afterOpening, close.index),
  };
}

/**
 * Lists the child elements of a body.
 *
 * @param body XML to scan for direct and nested children alike.
 * @param tag Local name of the children to collect.
 * @returns The raw XML of each child, in document order.
 */
export function childElements(body: string, tag: string): string[] {
  assertXmlBudget(body);
  return (
    body.match(
      new RegExp(
        `<${XML_PREFIX}${tag}\\b[^>]*/>|<${XML_PREFIX}${tag}\\b[^>]*>[\\s\\S]*?</${XML_PREFIX}${tag}\\s*>`,
        'g',
      ),
    ) ?? []
  );
}

/**
 * Reads the first child element of a body.
 *
 * @param body XML to search.
 * @param tag Local name of the child.
 * @returns The raw XML of the first match, or `undefined`.
 */
export function childElement(body: string, tag: string): string | undefined {
  return childElements(body, tag)[0];
}

/**
 * Reads one XML attribute with a linear scan.
 *
 * Deliberately not a regex: a hostile attribute list must not be able to force
 * backtracking proportional to its length. Prefixed names (`r:id`) are accepted
 * when `name` includes the prefix.
 *
 * @param xml Element to read.
 * @param name Attribute name.
 * @returns The value, or `undefined` when the attribute is absent.
 */
export function attributeOf(xml: string, name: string): string | undefined {
  const needle = `${name}="`;
  let from = 0;
  while (from < xml.length) {
    const at = xml.indexOf(needle, from);
    if (at < 0) return undefined;
    if (at > 0) {
      const before = xml.charCodeAt(at - 1);
      // Word-ish character before the name → this is a longer attribute's suffix.
      if (
        (before >= 48 && before <= 57) ||
        (before >= 65 && before <= 90) ||
        (before >= 97 && before <= 122) ||
        before === 95 ||
        before === 45 ||
        before === 58
      ) {
        from = at + 1;
        continue;
      }
    }
    const valueStart = at + needle.length;
    const valueEnd = xml.indexOf('"', valueStart);
    if (valueEnd < 0) return undefined;
    return xml.slice(valueStart, valueEnd);
  }
  return undefined;
}

/**
 * Adds or replaces an XML attribute on the opening tag of an element.
 *
 * @param xml Element to edit.
 * @param name Attribute name.
 * @param value Attribute value.
 * @returns The edited element.
 */
export function withAttribute(xml: string, name: string, value: string): string {
  const existing = attributeSpan(xml, name);
  if (existing !== undefined) {
    return `${xml.slice(0, existing.start)}${name}="${value}"${xml.slice(existing.end)}`;
  }
  return xml.replace(new RegExp(`^<${XML_PREFIX}[a-zA-Z]+`), (tag) => `${tag} ${name}="${value}"`);
}

/**
 * Sets an attribute in an attribute list.
 *
 * @param attributes Attribute text, leading space included.
 * @param name Attribute name.
 * @param value Attribute value.
 * @returns The updated attribute text.
 */
export function setAttribute(attributes: string, name: string, value: string): string {
  const existing = attributeSpan(attributes, name);
  if (existing !== undefined) {
    return `${attributes.slice(0, existing.start)}${name}="${value}"${attributes.slice(existing.end)}`;
  }
  return `${attributes} ${name}="${value}"`;
}

/**
 * Normalizes newlines the way Excel stores them in cell text and formulas.
 *
 * `xlsx-format` surfaces `\r\n` after a read even when the package held bare
 * `\n`. Writing those CRs back makes the library emit OOXML `_x000d_` escapes;
 * LibreOffice then treats the escape as literal text in recalculated strings.
 * Collapsing to `\n` matches the on-disk form Excel and LibreOffice agree on.
 *
 * @param value Raw string from the model or the library.
 * @returns The same text with CR/LF normalized to LF.
 */
export function normalizeSpreadsheetNewlines(value: string): string {
  return value.replace(/\r\n/g, '\n').replace(/\r/g, '\n');
}

/**
 * Escapes a value for XML element text.
 *
 * @param value Raw value.
 * @returns The escaped value.
 */
export function escapeText(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/**
 * Escapes a value for an XML attribute.
 *
 * @param value Raw value.
 * @returns The escaped value.
 */
export function escapeAttribute(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');
}

/**
 * Decodes the references an XML text may carry.
 *
 * @param text Escaped text.
 * @returns The text it stands for.
 */
export function decodeText(text: string): string {
  return text
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

/**
 * Replaces an element located in a document.
 *
 * @param xml Document to edit.
 * @param element Element bounds returned by {@link findElement}.
 * @param replacement XML to put in its place.
 * @returns The edited document.
 */
export function replaceElement(
  xml: string,
  element: { start: number; end: number },
  replacement: string,
): string {
  return `${xml.slice(0, element.start)}${replacement}${xml.slice(element.end)}`;
}

/**
 * Locates `name="…"` inside a fragment, respecting a word boundary before `name`.
 *
 * @param xml Fragment to search.
 * @param name Attribute name.
 * @returns Inclusive start and exclusive end of the `name="value"` span.
 */
function attributeSpan(xml: string, name: string): { start: number; end: number } | undefined {
  const needle = `${name}="`;
  let from = 0;
  while (from < xml.length) {
    const at = xml.indexOf(needle, from);
    if (at < 0) return undefined;
    if (at > 0) {
      const before = xml.charCodeAt(at - 1);
      if (
        (before >= 48 && before <= 57) ||
        (before >= 65 && before <= 90) ||
        (before >= 97 && before <= 122) ||
        before === 95 ||
        before === 45 ||
        before === 58
      ) {
        from = at + 1;
        continue;
      }
    }
    const valueStart = at + needle.length;
    const valueEnd = xml.indexOf('"', valueStart);
    if (valueEnd < 0) return undefined;
    return { start: at, end: valueEnd + 1 };
  }
  return undefined;
}
