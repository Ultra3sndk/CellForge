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

/** A `<row>` element written in its short form. */
const SELF_CLOSING_ROW = /<((?:\w+:)?row)\b([^>]*?)\/>/g;

/** A rich-text run's properties, which is where a font is described inline. */
const RICH_RUN_PROPERTIES = /<((?:\w+:)?rPr)\b[^>]*>[\s\S]*?<\/\1>/g;

/** The one font child the library's rich-text parser does not know. */
const CHARSET_ELEMENT = /<(?:\w+:)?charset\b[^>]*\/?>/g;

/**
 * Repairs the two constructs the library cannot read and Excel tolerates.
 *
 * @param bytes Content of the file.
 * @returns Content the library can read, or the original content.
 */
export function readableArchive(bytes: Uint8Array): Uint8Array {
  let archive: Record<string, Uint8Array>;
  try {
    archive = safeUnzip(bytes);
  } catch (error) {
    if (error instanceof ArchiveLimitError) throw error;
    return bytes;
  }

  let changed = false;
  for (const [name, content] of Object.entries(archive)) {
    if (!name.endsWith('.xml')) continue;
    const xml = strFromU8(content);
    let repaired = /^xl\/worksheets\/[^/]+\.xml$/.test(name)
      ? xml.replace(SELF_CLOSING_ROW, '<$1$2></$1>')
      : xml;
    if (repaired.includes('charset')) {
      repaired = repaired.replace(RICH_RUN_PROPERTIES, (block) => block.replace(CHARSET_ELEMENT, ''));
    }
    if (repaired !== xml) {
      archive[name] = strToU8(repaired);
      changed = true;
    }
  }

  return changed ? zipSync(archive) : bytes;
}
