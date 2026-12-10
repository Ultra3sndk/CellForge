/**
 * Pre-read repairs for constructs `xlsx-format` cannot parse and Excel tolerates.
 *
 * Kept outside `ooxml.ts` so the hybrid patch layer and the library workarounds
 * can evolve separately (audit C1 / roadmap phase 4).
 *
 * Both cases below were found by the corpus harness on real workbooks, and both
 * come from the library parsing XML with regular expressions rather than with a
 * parser:
 *
 * - `parseSheetData` splits `<sheetData>` on `</row>`, so a **self-closing row**
 *   (`<row r="4"/>`) is glued to the cells of the row that follows it.
 * - the rich-text run parser knows `<family>` and `<scheme>` but not `<charset>`.
 *
 * Nothing is written back: this repairs the bytes handed to the library, not the
 * document. Size ceilings come from {@link safeUnzip}.
 */

import { strFromU8, strToU8, zipSync } from 'fflate';

import { ArchiveLimitError, safeUnzip } from './archive.js';
import { assertXmlBudget } from './xml-text.js';

/** The one font child the library's rich-text parser does not know. */
const CHARSET_ELEMENT = /<(?:\w+:)?charset(?=[\s/>])[^>]*\/?>/g;

/**
 * Finds the closing `>` of a tag starting at `start`, ignoring `>` inside quotes.
 *
 * @param xml XML text.
 * @param start Offset after the tag name.
 * @returns Offset of `>`, or `-1` when absent.
 */
function findTagClose(xml: string, start: number): number {
  let quote = 0;
  for (let index = start; index < xml.length; index += 1) {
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

/**
 * Expands self-closing `<row .../>` elements into `<row ...></row>` in O(N) time.
 *
 * @param xml Worksheet XML.
 * @returns The repaired XML.
 */
function expandSelfClosingRows(xml: string): string {
  if (!xml.includes('row')) return xml;
  const tag = /<((?:\w+:)?row)(?=[\s/>])/g;
  let output = '';
  let lastIndex = 0;
  for (let match = tag.exec(xml); match !== null; match = tag.exec(xml)) {
    const close = findTagClose(xml, tag.lastIndex);
    if (close < 0) break;
    tag.lastIndex = close + 1;
    if (xml.charCodeAt(close - 1) === 47) {
      output += `${xml.slice(lastIndex, match.index)}<${match[1]!}${xml.slice(match.index + match[0].length, close - 1)}></${match[1]!}>`;
      lastIndex = close + 1;
    }
  }
  return lastIndex === 0 ? xml : output + xml.slice(lastIndex);
}

/**
 * Removes `<charset>` elements inside non-self-closing `<rPr>...</rPr>` blocks in O(N) time.
 *
 * Self-closing `<rPr/>` elements are skipped rather than treated as openings,
 * preventing corruption of subsequent runs and eliminating quadratic backtracking.
 *
 * @param xml Part XML.
 * @returns The repaired XML.
 */
function stripCharsetFromRPr(xml: string): string {
  const openTag = /<((?:\w+:)?rPr)(?=[\s/>])/g;
  let output = '';
  let lastIndex = 0;
  for (let match = openTag.exec(xml); match !== null; match = openTag.exec(xml)) {
    const openEnd = findTagClose(xml, openTag.lastIndex);
    if (openEnd < 0) break;
    // Skip self-closing `<rPr/>` — it has no body and no closing tag.
    if (xml.charCodeAt(openEnd - 1) === 47) {
      openTag.lastIndex = openEnd + 1;
      continue;
    }
    const closePrefix = `</${match[1]!}`;
    const closeStart = xml.indexOf(closePrefix, openEnd + 1);
    if (closeStart < 0) break;
    let closeEnd = closeStart + closePrefix.length;
    while (closeEnd < xml.length && xml.charCodeAt(closeEnd) <= 32) closeEnd += 1;
    if (closeEnd >= xml.length || xml.charCodeAt(closeEnd) !== 62) {
      openTag.lastIndex = openEnd + 1;
      continue;
    }
    const body = xml.slice(openEnd + 1, closeStart);
    if (body.includes('charset')) {
      const cleaned = body.replace(CHARSET_ELEMENT, '');
      if (cleaned !== body) {
        output += `${xml.slice(lastIndex, openEnd + 1)}${cleaned}`;
        lastIndex = closeStart;
      }
    }
    openTag.lastIndex = closeEnd + 1;
  }
  return lastIndex === 0 ? xml : output + xml.slice(lastIndex);
}

/**
 * Strips attributes (such as `xml:space="preserve"`) from non-self-closing `<v ...>`
 * opening tags in worksheet XML.
 *
 * `xlsx-format` extracts cell values with a regex expecting bare `<v>...</v>` and
 * silently drops cached formula string values whenever Excel emits
 * `<v xml:space="preserve">...</v>`.
 *
 * @param xml Worksheet XML.
 * @returns The repaired XML.
 */
function stripAttributesFromValueTags(xml: string): string {
  if (!xml.includes('<v ') && !xml.includes(':v ')) return xml;
  const tag = /<((?:\w+:)?v)\s+/g;
  let output = '';
  let lastIndex = 0;
  for (let match = tag.exec(xml); match !== null; match = tag.exec(xml)) {
    const close = findTagClose(xml, tag.lastIndex);
    if (close < 0) break;
    tag.lastIndex = close + 1;
    // Skip self-closing `<v .../>`.
    if (xml.charCodeAt(close - 1) === 47) continue;
    output += `${xml.slice(lastIndex, match.index)}<${match[1]!}>`;
    lastIndex = close + 1;
  }
  return lastIndex === 0 ? xml : output + xml.slice(lastIndex);
}

/**
 * Repairs the constructs the library cannot read and Excel tolerates.
 *
 * @param bytes Content of the file.
 * @param unzipped Optional already-decompressed archive to avoid re-unzipping.
 * @returns Content the library can read, or the original content.
 */
export function readableArchive(
  bytes: Uint8Array,
  unzipped?: Readonly<Record<string, Uint8Array>>,
): Uint8Array {
  let source: Readonly<Record<string, Uint8Array>>;
  if (unzipped !== undefined) {
    source = unzipped;
  } else {
    try {
      source = safeUnzip(bytes);
    } catch (error) {
      if (error instanceof ArchiveLimitError) throw error;
      return bytes;
    }
  }

  let patched: Record<string, Uint8Array> | undefined;
  for (const [name, content] of Object.entries(source)) {
    if (!name.endsWith('.xml')) continue;
    const xml = strFromU8(content);
    assertXmlBudget(xml, name);
    let repaired = /^xl\/worksheets\/[^/]+\.xml$/.test(name)
      ? stripAttributesFromValueTags(expandSelfClosingRows(xml))
      : xml;
    if (repaired.includes('charset')) {
      repaired = stripCharsetFromRPr(repaired);
    }
    if (repaired !== xml) {
      if (patched === undefined) {
        patched = Object.create(null) as Record<string, Uint8Array>;
        for (const [entryName, entryBytes] of Object.entries(source)) patched[entryName] = entryBytes;
      }
      patched[name] = strToU8(repaired);
    }
  }

  return patched !== undefined ? zipSync(patched) : bytes;
}
