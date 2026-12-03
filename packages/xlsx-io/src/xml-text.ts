/**
 * Small XML text helpers used by the OOXML surgery layer.
 *
 * All scanners are linear (`O(N)`) and enforce {@link MAX_XML_PART_CHARS} so
 * hostile XML parts cannot trigger catastrophic regex backtracking. Comments
 * and CDATA sections are skipped cleanly, nested same-name elements are paired
 * by depth, and attribute lookups only inspect opening tags.
 */

import { ArchiveLimitError } from './archive.js';

/** Namespace prefixes Excel and the writer may use are both accepted. */
export const XML_PREFIX = '(?:\\w+:)?';

/**
 * Largest XML part accepted as text, in characters (32 MiB).
 *
 * Absolute ZIP ceilings already bound expanded bytes; this second tripwire stops
 * a single hostile part from consuming unbounded memory or CPU after decompression.
 */
export const MAX_XML_PART_CHARS = 32 * 1024 * 1024;

/** Control characters forbidden by XML 1.0. */
// eslint-disable-next-line no-control-regex
const ILLEGAL_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;

/**
 * Refuses an XML string that is too large to walk.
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

function isNameStart(ch: number): boolean {
  return (ch >= 65 && ch <= 90) || (ch >= 97 && ch <= 122) || ch === 95;
}

function isNameChar(ch: number): boolean {
  return (
    isNameStart(ch) ||
    (ch >= 48 && ch <= 57) ||
    ch === 45 || // -
    ch === 46 || // .
    ch === 58 // :
  );
}

/**
 * Finds the closing `>` of a tag, ignoring `>` inside quoted attributes.
 *
 * @param xml Document text.
 * @param from Index at or after the tag name.
 * @returns Offset of `>`, or `-1` if unclosed.
 */
function findTagEnd(xml: string, from: number): number {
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

/** One scanned XML tag token. */
interface ScannedTag {
  start: number;
  end: number;
  nameEnd: number;
  rawName: string;
  local: string;
  closing: boolean;
  selfClosing: boolean;
}

/**
 * Iterates XML element tags linearly in O(N), skipping comments, CDATA, PIs,
 * and DOCTYPE declarations. Returning `false` from `visitor` stops the scan.
 *
 * @param xml XML text.
 * @param visitor Callback invoked for each element tag.
 */
function scanTags(xml: string, visitor: (tag: ScannedTag) => boolean | void): void {
  let pos = 0;
  while (pos < xml.length) {
    const i = xml.indexOf('<', pos);
    if (i < 0) return;
    if (xml.startsWith('<!--', i)) {
      const close = xml.indexOf('-->', i + 4);
      if (close < 0) return;
      pos = close + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', i)) {
      const close = xml.indexOf(']]>', i + 9);
      if (close < 0) return;
      pos = close + 3;
      continue;
    }
    if (xml.startsWith('<?', i)) {
      const close = xml.indexOf('?>', i + 2);
      if (close < 0) return;
      pos = close + 2;
      continue;
    }
    if (xml.startsWith('<!', i)) {
      const close = findTagEnd(xml, i + 2);
      if (close < 0) return;
      pos = close + 1;
      continue;
    }
    const closing = xml.charCodeAt(i + 1) === 47;
    const nameStart = closing ? i + 2 : i + 1;
    if (nameStart >= xml.length || !isNameStart(xml.charCodeAt(nameStart))) {
      pos = i + 1;
      continue;
    }
    let nameEnd = nameStart + 1;
    while (nameEnd < xml.length && isNameChar(xml.charCodeAt(nameEnd))) nameEnd += 1;
    if (nameEnd < xml.length) {
      const after = xml.charCodeAt(nameEnd);
      if (after > 32 && after !== 47 && after !== 62) {
        pos = i + 1;
        continue;
      }
    }
    const tagEnd = findTagEnd(xml, nameEnd);
    if (tagEnd < 0) return;
    const selfClosing = !closing && xml.charCodeAt(tagEnd - 1) === 47;
    const rawName = xml.slice(nameStart, nameEnd);
    const colon = rawName.indexOf(':');
    const local = colon < 0 ? rawName : rawName.slice(colon + 1);
    pos = tagEnd + 1;
    if (
      visitor({
        start: i,
        end: tagEnd + 1,
        nameEnd,
        rawName,
        local,
        closing,
        selfClosing,
      }) === false
    ) {
      return;
    }
  }
}

/** One direct child of a root XML element. */
export interface DirectChildElement {
  /** Local name without namespace prefix. */
  name: string;
  /** Qualified name as written in the document. */
  rawName: string;
  /** Inclusive start offset in the XML string. */
  start: number;
  /** Exclusive end offset in the XML string. */
  end: number;
}

/**
 * Lists the direct children of the root element in a document using a linear
 * depth-aware scan (ignoring comments, CDATA, PIs, and nested descendants).
 *
 * @param xml XML document or element.
 * @returns Direct child spans in document order.
 */
export function directChildren(xml: string): DirectChildElement[] {
  assertXmlBudget(xml);
  const children: DirectChildElement[] = [];
  let depth = 0;
  let current: { name: string; rawName: string; start: number } | undefined;
  scanTags(xml, (tag) => {
    if (tag.closing) {
      if (depth > 0) depth -= 1;
      if (depth === 1 && current !== undefined) {
        children.push({
          name: current.name,
          rawName: current.rawName,
          start: current.start,
          end: tag.end,
        });
        current = undefined;
      }
      return;
    }
    if (depth === 1) {
      if (tag.selfClosing) {
        children.push({
          name: tag.local,
          rawName: tag.rawName,
          start: tag.start,
          end: tag.end,
        });
      } else {
        current = { name: tag.local, rawName: tag.rawName, start: tag.start };
      }
    }
    if (!tag.selfClosing) depth += 1;
  });
  return children;
}

/**
 * Locates one element and returns its bounds, attributes, and body.
 *
 * @param xml Document to search.
 * @param tag Local name of the element, without its namespace prefix (or qualified name if containing `:`).
 * @returns The element description, or `undefined` when it is absent.
 */
export function findElement(
  xml: string,
  tag: string,
): { start: number; end: number; attributes: string; body: string } | undefined {
  assertXmlBudget(xml);
  const matchQualified = tag.includes(':');
  let depth = 0;
  let openStart = -1;
  let openAttrs = '';
  let bodyStart = -1;
  let found: { start: number; end: number; attributes: string; body: string } | undefined;

  scanTags(xml, (entry) => {
    const matches = matchQualified ? entry.rawName === tag : entry.local === tag;
    if (!matches) return;
    if (entry.closing) {
      if (depth > 0) {
        depth -= 1;
        if (depth === 0) {
          found = {
            start: openStart,
            end: entry.end,
            attributes: openAttrs,
            body: xml.slice(bodyStart, entry.start),
          };
          return false;
        }
      }
      return;
    }
    if (entry.selfClosing) {
      if (depth === 0) {
        found = {
          start: entry.start,
          end: entry.end,
          attributes: xml.slice(entry.nameEnd, entry.end - 2),
          body: '',
        };
        return false;
      }
      return;
    }
    if (depth === 0) {
      openStart = entry.start;
      openAttrs = xml.slice(entry.nameEnd, entry.end - 1);
      bodyStart = entry.end;
    }
    depth += 1;
  });

  return found;
}

/**
 * Lists matching elements inside an XML fragment in linear time.
 *
 * Comments and CDATA sections are skipped and nested elements with the same
 * tag name are kept whole rather than prematurely closed.
 *
 * @param body XML to scan for direct and nested elements alike.
 * @param tag Local name of the elements to collect (or qualified name if containing `:`).
 * @returns The raw XML of each element, in document order.
 */
export function childElements(body: string, tag: string): string[] {
  assertXmlBudget(body);
  const matchQualified = tag.includes(':');
  const results: string[] = [];
  let depth = 0;
  let openStart = -1;

  scanTags(body, (entry) => {
    const matches = matchQualified ? entry.rawName === tag : entry.local === tag;
    if (!matches) return;
    if (entry.closing) {
      if (depth > 0) {
        depth -= 1;
        if (depth === 0) {
          results.push(body.slice(openStart, entry.end));
        }
      }
      return;
    }
    if (entry.selfClosing) {
      if (depth === 0) results.push(body.slice(entry.start, entry.end));
      return;
    }
    if (depth === 0) openStart = entry.start;
    depth += 1;
  });

  return results;
}

/**
 * Reads the first matching element of a body.
 *
 * @param body XML to search.
 * @param tag Local name of the child.
 * @returns The raw XML of the first match, or `undefined`.
 */
export function childElement(body: string, tag: string): string | undefined {
  const match = findElement(body, tag);
  return match === undefined ? undefined : body.slice(match.start, match.end);
}

/**
 * Reads one XML attribute from an element's opening tag or an attribute list
 * with a linear scan.
 *
 * Never descends into child elements or text content, supports both single and
 * double quotes as well as whitespace around `=`.
 *
 * @param xml Element or attribute list to read.
 * @param name Attribute name.
 * @returns The raw attribute value, or `undefined` when the attribute is absent.
 */
export function attributeOf(xml: string, name: string): string | undefined {
  const span = attributeSpan(xml, name);
  return span === undefined ? undefined : xml.slice(span.valueStart, span.valueEnd);
}

/**
 * Adds or replaces an XML attribute on the opening tag of an element.
 *
 * @param xml Element to edit.
 * @param name Attribute name.
 * @param value Attribute value (escaped for XML attributes).
 * @returns The edited element.
 */
export function withAttribute(xml: string, name: string, value: string): string {
  const escaped = escapeAttribute(value);
  const existing = attributeSpan(xml, name);
  if (existing !== undefined) {
    return `${xml.slice(0, existing.start)}${name}="${escaped}"${xml.slice(existing.end)}`;
  }
  return xml.replace(/^(\s*<(?:[A-Za-z_][\w.-]*:)?[A-Za-z_][\w.-]*)/, (tag) => `${tag} ${name}="${escaped}"`);
}

/**
 * Sets an attribute in an attribute list.
 *
 * @param attributes Attribute text, leading space included.
 * @param name Attribute name.
 * @param value Attribute value (escaped for XML attributes).
 * @returns The updated attribute text.
 */
export function setAttribute(attributes: string, name: string, value: string): string {
  const escaped = escapeAttribute(value);
  const existing = attributeSpan(attributes, name);
  if (existing !== undefined) {
    return `${attributes.slice(0, existing.start)}${name}="${escaped}"${attributes.slice(existing.end)}`;
  }
  return `${attributes} ${name}="${escaped}"`;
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
 * Removes control characters forbidden by XML 1.0.
 *
 * @param value Raw text.
 * @returns The text without illegal XML 1.0 characters.
 */
export function stripIllegalXmlChars(value: string): string {
  return value.replace(ILLEGAL_XML_CHARS, '');
}

/**
 * Escapes a value for XML element text, stripping illegal XML 1.0 control chars.
 *
 * @param value Raw value.
 * @returns The escaped value.
 */
export function escapeText(value: string): string {
  return stripIllegalXmlChars(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

/**
 * Escapes a value for a double-quoted XML attribute, stripping illegal XML 1.0
 * control chars and encoding newlines/tabs so they survive XML attribute normalization.
 *
 * @param value Raw value.
 * @returns The escaped value.
 */
export function escapeAttribute(value: string): string {
  return stripIllegalXmlChars(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\n/g, '&#10;')
    .replace(/\r/g, '&#13;')
    .replace(/\t/g, '&#9;');
}

/** Checks whether a numeric code point is valid in XML 1.0 and safe for `String.fromCodePoint`. */
function isValidXmlCodePoint(code: number): boolean {
  return (
    Number.isInteger(code) &&
    (code === 0x09 ||
      code === 0x0a ||
      code === 0x0d ||
      (code >= 0x20 && code <= 0xd7ff) ||
      (code >= 0xe000 && code <= 0xfffd) ||
      (code >= 0x10000 && code <= 0x10ffff))
  );
}

/**
 * Decodes named and numeric character references in XML text or attribute values.
 *
 * Invalid or out-of-range numeric references (including surrogates and values
 * above `0x10FFFF`) are left untouched rather than throwing `RangeError`.
 *
 * @param text Escaped text.
 * @returns The decoded text.
 */
export function decodeText(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(
    /&(?:#x([0-9a-fA-F]+)|#(\d+)|(lt|gt|quot|apos|amp));/g,
    (match, hex: string | undefined, dec: string | undefined, named: string | undefined) => {
      if (hex !== undefined) {
        const code = Number.parseInt(hex, 16);
        return isValidXmlCodePoint(code) ? String.fromCodePoint(code) : match;
      }
      if (dec !== undefined) {
        const code = Number.parseInt(dec, 10);
        return isValidXmlCodePoint(code) ? String.fromCodePoint(code) : match;
      }
      switch (named) {
        case 'lt':
          return '<';
        case 'gt':
          return '>';
        case 'quot':
          return '"';
        case 'apos':
          return "'";
        case 'amp':
          return '&';
        default:
          return match;
      }
    },
  );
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

/** Span of an XML attribute in a tag or attribute list. */
interface AttributeMatch {
  start: number;
  end: number;
  valueStart: number;
  valueEnd: number;
}

/**
 * Computes the slice containing attributes: the opening tag only when `xml`
 * begins with `<`, or the whole fragment when `xml` is an attribute list.
 */
function attributeRegion(xml: string): { start: number; end: number } {
  let index = 0;
  while (index < xml.length && xml.charCodeAt(index) <= 32) index += 1;
  if (index < xml.length && xml.charCodeAt(index) === 60) {
    let pos = index + 1;
    if (pos < xml.length && xml.charCodeAt(pos) === 47) return { start: 0, end: 0 };
    while (pos < xml.length && isNameChar(xml.charCodeAt(pos))) pos += 1;
    const tagEnd = findTagEnd(xml, pos);
    if (tagEnd < 0) return { start: pos, end: xml.length };
    const end = xml.charCodeAt(tagEnd - 1) === 47 ? tagEnd - 1 : tagEnd;
    return { start: pos, end };
  }
  return { start: 0, end: xml.length };
}

/**
 * Locates an attribute inside an opening tag or attribute list, supporting
 * single/double quotes and optional whitespace around `=`.
 *
 * @param xml Element or attribute fragment to search.
 * @param name Attribute name.
 * @returns Attribute and value offsets, or `undefined` when absent.
 */
function attributeSpan(xml: string, name: string): AttributeMatch | undefined {
  const region = attributeRegion(xml);
  let i = region.start;
  while (i < region.end) {
    while (i < region.end && xml.charCodeAt(i) <= 32) i += 1;
    if (i >= region.end) break;
    const nameStart = i;
    while (i < region.end && isNameChar(xml.charCodeAt(i))) i += 1;
    if (i === nameStart) {
      i += 1;
      continue;
    }
    const nameEnd = i;
    while (i < region.end && xml.charCodeAt(i) <= 32) i += 1;
    if (i >= region.end || xml.charCodeAt(i) !== 61) continue;
    i += 1;
    while (i < region.end && xml.charCodeAt(i) <= 32) i += 1;
    if (i >= region.end) break;
    const quote = xml.charCodeAt(i);
    if (quote !== 34 && quote !== 39) continue;
    const valueStart = i + 1;
    const valueEnd = xml.indexOf(quote === 34 ? '"' : "'", valueStart);
    if (valueEnd < 0 || valueEnd >= region.end) return undefined;
    const attrEnd = valueEnd + 1;
    if (nameEnd - nameStart === name.length && xml.startsWith(name, nameStart)) {
      return { start: nameStart, end: attrEnd, valueStart, valueEnd };
    }
    i = attrEnd;
  }
  return undefined;
}
