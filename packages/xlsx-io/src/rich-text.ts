/**
 * Cell rich-text runs (`<si><r>...</r></si>` and inline `<is><r>...</r></is>`).
 *
 * Reads per-run typography (`bold`, `italic`, `underline`, `strike`, `color`,
 * `fontSize`, `fontName`) into `CellModel.richText` and serializes them back as
 * dedicated shared-string entries in `xl/sharedStrings.xml` on save.
 *
 * Honesty rule: if a source file carries run attributes that the model does not
 * represent (such as `charset`, `vertAlign`, `outline`, `shadow`, `scheme`,
 * non-single underlines, phonetic `<rPh>`, or non-RGB theme/indexed run colours),
 * {@link extractRichText} reports `hasUnmodeledRichText = true` so the
 * compatibility report still announces `'richText'`.
 */

import { strFromU8, strToU8 } from 'fflate';
import {
  DEFAULT_INDEXED_COLORS,
  DEFAULT_THEME_PALETTE,
  cloneRichTextRuns,
  normalizeRichTextRuns,
  normalizeThemeColor,
  resolveThemeColor,
  type RichTextRunModel,
  type WorkbookModel,
} from '@cellforge/model';

import {
  NS_MAIN,
  addRelationship,
  ensureContentType,
  escapeAttr,
  escapeBody,
  freeRelationshipId,
  readRelationships,
  sheetPartPaths,
} from './package-parts.js';
import { findTagEnd } from './ooxml-shared.js';
import { readIndexedColors } from './ooxml-styles.js';
import {
  assertXmlBudget,
  attributeOf,
  decodeText,
  directChildren,
  findElement,
  setAttribute,
} from './xml-text.js';

const REL_SHARED_STRINGS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings';
const CT_SHARED_STRINGS = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
const FALSY = new Set(['0', 'false']);

/** Outcome of extracting rich text from an archive. */
export interface RichTextExtractionResult {
  /** Number of cells populated with `richText`. */
  extractedCells: number;
  /** `true` when any source rich-text run carries attributes the model cannot preserve. */
  hasUnmodeledRichText: boolean;
}

/**
 * Reports whether any cell in the workbook holds modelled rich-text runs.
 *
 * @param model Workbook to inspect.
 * @returns `true` when at least one non-formula cell carries rich-text runs.
 */
export function workbookHasRichText(model: WorkbookModel): boolean {
  for (const sheet of model.sheets) {
    for (const cell of sheet.cells.values()) {
      if (cell.f === undefined && cell.richText !== undefined && cell.richText.length > 0) {
        return true;
      }
    }
  }
  return false;
}

/** Extracts inner body of a single XML element string. */
function elementBody(xml: string): string {
  const openEnd = findTagEnd(xml, 0);
  if (openEnd < 0 || xml.charCodeAt(openEnd - 1) === 47) return '';
  const lastClose = xml.lastIndexOf('</');
  return lastClose > openEnd ? xml.slice(openEnd + 1, lastClose) : '';
}

/** Parses one `<si>...</si>` or `<is>...</is>` element into runs, returning `undefined` when plain text. */
function parseRichRuns(
  containerXml: string,
  palette: readonly string[],
  indexedColors: readonly string[],
): { runs: RichTextRunModel[]; unmodeled: boolean } | undefined {
  const children = directChildren(containerXml);
  let unmodeled = false;
  const rawRuns: RichTextRunModel[] = [];

  for (const child of children) {
    if (child.name === 'rPh' || child.name === 'phoneticPr') {
      unmodeled = true;
      continue;
    }
    if (child.name !== 'r') continue;

    const rXml = containerXml.slice(child.start, child.end);
    const runChildren = directChildren(rXml);
    let text = '';
    const run: RichTextRunModel = { text: '' };

    for (const part of runChildren) {
      const partXml = rXml.slice(part.start, part.end);
      if (part.name === 't') {
        text += decodeText(elementBody(partXml));
      } else if (part.name === 'rPr') {
        for (const prop of directChildren(partXml)) {
          const propXml = partXml.slice(prop.start, prop.end);
          const val = attributeOf(propXml, 'val');
          switch (prop.name) {
            case 'b':
              if (val === undefined || !FALSY.has(val.toLowerCase())) run.bold = true;
              break;
            case 'i':
              if (val === undefined || !FALSY.has(val.toLowerCase())) run.italic = true;
              break;
            case 'u': {
              const lower = val?.toLowerCase();
              if (lower === 'none') {
                // explicit none
              } else if (lower === undefined || lower === 'single') {
                run.underline = true;
              } else {
                run.underline = true;
                unmodeled = true;
              }
              break;
            }
            case 'strike':
              if (val === undefined || !FALSY.has(val.toLowerCase())) run.strike = true;
              break;
            case 'sz': {
              const parsed = val === undefined ? Number.NaN : Number(val);
              if (Number.isFinite(parsed) && parsed > 0) run.fontSize = parsed;
              else unmodeled = true;
              break;
            }
            case 'rFont':
              if (val !== undefined && val.trim() !== '') run.fontName = decodeText(val);
              else unmodeled = true;
              break;
            case 'color': {
              const rgb = attributeOf(propXml, 'rgb');
              const theme = attributeOf(propXml, 'theme');
              const indexed = attributeOf(propXml, 'indexed');
              const tint = attributeOf(propXml, 'tint');
              if (
                rgb !== undefined &&
                /^[0-9A-Fa-f]{6,8}$/.test(rgb) &&
                theme === undefined &&
                indexed === undefined &&
                tint === undefined
              ) {
                const hex6 = rgb.length === 8 ? rgb.slice(2) : rgb;
                run.color = `#${hex6.toUpperCase()}`;
              } else if (theme !== undefined) {
                const parsedTint = tint === undefined ? undefined : Number(tint);
                const normalizedTheme = normalizeThemeColor({
                  theme: Number(theme),
                  ...(parsedTint !== undefined && Number.isFinite(parsedTint) ? { tint: parsedTint } : {}),
                });
                const resolved =
                  normalizedTheme === undefined ? undefined : resolveThemeColor(normalizedTheme, palette);
                if (resolved !== undefined) {
                  run.color = `#${resolved.slice(-6).toUpperCase()}`;
                } else {
                  unmodeled = true;
                }
              } else if (indexed !== undefined) {
                const idx = Number(indexed);
                if (idx === 64 || idx === 65) {
                  // System auto foreground/background: keep default run colour.
                } else if (idx === 80) {
                  run.color = '#FFFFE1';
                } else if (idx === 81) {
                  run.color = '#000000';
                } else {
                  const resolved = indexedColors[idx];
                  if (resolved !== undefined) {
                    run.color = `#${resolved.slice(-6).toUpperCase()}`;
                  } else {
                    unmodeled = true;
                  }
                }
              } else {
                unmodeled = true;
              }
              break;
            }
            case 'family':
            case 'scheme':
              // Font-substitution metadata without visual effect when name & size are present.
              break;
            default:
              // charset, vertAlign, outline, shadow, condense, extend, etc.
              unmodeled = true;
              break;
          }
        }
      }
    }

    run.text = text;
    rawRuns.push(run);
  }

  if (rawRuns.length === 0) return undefined;
  const normalized = normalizeRichTextRuns(rawRuns);
  return { runs: normalized.length > 0 ? normalized : rawRuns, unmodeled };
}

/**
 * Extracts rich-text runs from `xl/sharedStrings.xml` and inline strings into `model`.
 *
 * @param archive Already-decompressed archive, if available.
 * @param model Workbook built from the archive.
 * @returns Extraction stats and whether any unmodeled run attributes remain.
 */
export function extractRichText(
  archive: Readonly<Record<string, Uint8Array>> | undefined,
  model: WorkbookModel,
): RichTextExtractionResult {
  if (archive === undefined) return { extractedCells: 0, hasUnmodeledRichText: false };

  let hasUnmodeledRichText = false;
  let extractedCells = 0;

  const palette = model.themePalette ?? DEFAULT_THEME_PALETTE;
  const stylesBytes = archive['xl/styles.xml'];
  const indexedColors = stylesBytes === undefined ? DEFAULT_INDEXED_COLORS : readIndexedColors(strFromU8(stylesBytes));

  // 1. Parse rich `<si>` entries from xl/sharedStrings.xml.
  const sharedRich = new Map<number, { runs: RichTextRunModel[]; unmodeled: boolean }>();
  const sstBytes = archive['xl/sharedStrings.xml'];
  if (sstBytes !== undefined) {
    const sstXml = strFromU8(sstBytes);
    assertXmlBudget(sstXml, 'xl/sharedStrings.xml');
    const sst = findElement(sstXml, 'sst');
    if (sst !== undefined) {
      const sstFull = sstXml.slice(sst.start, sst.end);
      let index = 0;
      for (const child of directChildren(sstFull)) {
        if (child.name !== 'si') continue;
        const siXml = sstFull.slice(child.start, child.end);
        const parsed = parseRichRuns(siXml, palette, indexedColors);
        if (parsed !== undefined) {
          sharedRich.set(index, parsed);
          if (parsed.unmodeled) hasUnmodeledRichText = true;
        } else if (siXml.includes('<rPh')) {
          hasUnmodeledRichText = true;
        }
        index += 1;
      }
    }
  }

  // 2. Map shared-string and inline-string rich runs onto worksheet cells.
  const parts = sheetPartPaths(archive as Record<string, Uint8Array>);
  for (let sheetIndex = 0; sheetIndex < model.sheets.length; sheetIndex += 1) {
    const sheet = model.sheets[sheetIndex]!;
    const partPath = parts[sheetIndex];
    if (partPath === undefined) continue;
    const sheetBytes = archive[partPath];
    if (sheetBytes === undefined) continue;
    const sheetXml = strFromU8(sheetBytes);
    assertXmlBudget(sheetXml, partPath);

    // Fast skip if neither shared rich strings nor inline rich strings exist here.
    const hasInlineRich = sheetXml.includes('inlineStr') && sheetXml.includes('<r');
    if (sharedRich.size === 0 && !hasInlineRich) continue;

    const tagPattern = /<(?:\w+:)?c(?=[\s/>])/g;
    for (let match = tagPattern.exec(sheetXml); match !== null; match = tagPattern.exec(sheetXml)) {
      const openingEnd = findTagEnd(sheetXml, tagPattern.lastIndex);
      if (openingEnd < 0) break;
      const opening = sheetXml.slice(match.index, openingEnd + 1);
      const selfClosing = sheetXml.charCodeAt(openingEnd - 1) === 47;
      if (selfClosing) {
        tagPattern.lastIndex = openingEnd + 1;
        continue;
      }
      const closeIndex = sheetXml.indexOf('</c>', openingEnd + 1);
      if (closeIndex < 0) break;
      tagPattern.lastIndex = closeIndex + 4;

      const cellType = attributeOf(opening, 't');
      if (cellType !== 's' && cellType !== 'inlineStr') continue;
      const ref = attributeOf(opening, 'r')?.toUpperCase();
      if (ref === undefined) continue;
      const cell = sheet.cells.get(ref);
      if (cell === undefined || cell.f !== undefined) continue;

      const body = sheetXml.slice(openingEnd + 1, closeIndex);
      if (cellType === 's') {
        if (sharedRich.size === 0) continue;
        const vElem = findElement(body, 'v');
        if (vElem === undefined) continue;
        const sstIndex = Number.parseInt(vElem.body.trim(), 10);
        const entry = sharedRich.get(sstIndex);
        if (entry === undefined) continue;
        cell.richText = cloneRichTextRuns(entry.runs);
        extractedCells += 1;
      } else if (cellType === 'inlineStr') {
        const isElem = findElement(body, 'is');
        if (isElem === undefined) continue;
        const parsed = parseRichRuns(body.slice(isElem.start, isElem.end), palette, indexedColors);
        if (parsed === undefined) continue;
        cell.richText = cloneRichTextRuns(parsed.runs);
        if (parsed.unmodeled) hasUnmodeledRichText = true;
        extractedCells += 1;
      }
    }
  }

  return { extractedCells, hasUnmodeledRichText };
}

/** Serializes a cell's rich-text runs into an OOXML `<si>` element. */
function serializeRichSi(runs: readonly RichTextRunModel[]): string {
  const parts: string[] = [];
  for (const run of runs) {
    const props: string[] = [];
    if (run.bold) props.push('<b/>');
    if (run.italic) props.push('<i/>');
    if (run.underline) props.push('<u/>');
    if (run.strike) props.push('<strike/>');
    if (run.fontSize !== undefined && Number.isFinite(run.fontSize) && run.fontSize > 0) {
      props.push(`<sz val="${String(run.fontSize)}"/>`);
    }
    if (run.color !== undefined) {
      const clean = run.color.replace(/^#/, '').toUpperCase();
      const argb = clean.length === 6 ? `FF${clean}` : clean.length === 8 ? clean : undefined;
      if (argb !== undefined && /^[0-9A-F]{8}$/.test(argb)) {
        props.push(`<color rgb="${argb}"/>`);
      }
    }
    if (run.fontName !== undefined && run.fontName.trim() !== '') {
      props.push(`<rFont val="${escapeAttr(run.fontName)}"/>`);
    }
    const rPr = props.length > 0 ? `<rPr>${props.join('')}</rPr>` : '';
    const preserve = /^\s|\s$|[\r\n\t]/.test(run.text);
    const tOpen = preserve ? '<t xml:space="preserve">' : '<t>';
    parts.push(`<r>${rPr}${tOpen}${escapeBody(run.text)}</t></r>`);
  }
  return `<si>${parts.join('')}</si>`;
}

/**
 * Patches `xl/sharedStrings.xml` and worksheet cells in place to emit modelled rich-text runs.
 *
 * @param archive Decompressed package, edited in place.
 * @param model Workbook owning the rich-text cells.
 * @returns `true` when at least one rich-text cell was written.
 */
export function applyRichTextArchive(
  archive: Record<string, Uint8Array>,
  model: WorkbookModel,
): boolean {
  // Gather per-sheet rich-text cells.
  const perSheet = new Map<number, Map<string, RichTextRunModel[]>>();
  for (let sheetIndex = 0; sheetIndex < model.sheets.length; sheetIndex += 1) {
    const sheet = model.sheets[sheetIndex]!;
    for (const [key, cell] of sheet.cells) {
      if (cell.f !== undefined || cell.richText === undefined || cell.richText.length === 0) continue;
      let map = perSheet.get(sheetIndex);
      if (map === undefined) {
        map = new Map();
        perSheet.set(sheetIndex, map);
      }
      map.set(key.toUpperCase(), cell.richText);
    }
  }
  if (perSheet.size === 0) return false;

  // Ensure xl/sharedStrings.xml exists.
  let sstXml: string;
  if (archive['xl/sharedStrings.xml'] === undefined) {
    sstXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><sst xmlns="${NS_MAIN}" count="0" uniqueCount="0"></sst>`;
    if (archive['xl/workbook.xml'] !== undefined) {
      const existingRels = readRelationships(archive, 'xl/workbook.xml');
      if (!existingRels.some((rel) => rel.type === REL_SHARED_STRINGS)) {
        const id = freeRelationshipId(existingRels, 'cfrt');
        addRelationship(archive, 'xl/workbook.xml', {
          id,
          type: REL_SHARED_STRINGS,
          target: 'sharedStrings.xml',
        });
      }
    }
    if (archive['[Content_Types].xml'] !== undefined) {
      ensureContentType(archive, 'xl/sharedStrings.xml', CT_SHARED_STRINGS);
    }
  } else {
    sstXml = strFromU8(archive['xl/sharedStrings.xml']);
    assertXmlBudget(sstXml, 'xl/sharedStrings.xml');
  }

  const sstElement = findElement(sstXml, 'sst');
  if (sstElement === undefined) return false;

  const sstFull = sstXml.slice(sstElement.start, sstElement.end);
  const existingSiCount = directChildren(sstFull).filter((c) => c.name === 'si').length;
  const existingCountAttr = attributeOf(sstElement.attributes, 'count');
  let totalCount = existingCountAttr !== undefined ? Number.parseInt(existingCountAttr, 10) : existingSiCount;
  if (!Number.isFinite(totalCount) || totalCount < existingSiCount) totalCount = existingSiCount;

  let nextSiIndex = existingSiCount;
  const appendedSi: string[] = [];
  const siCache = new Map<string, number>();

  // Map (sheetIndex, cellKey) -> new shared string index.
  const cellTargetIndex = new Map<number, Map<string, number>>();
  for (const [sheetIndex, cells] of perSheet) {
    const targetMap = new Map<string, number>();
    for (const [cellKey, runs] of cells) {
      const siXml = serializeRichSi(runs);
      let idx = siCache.get(siXml);
      if (idx === undefined) {
        idx = nextSiIndex;
        nextSiIndex += 1;
        siCache.set(siXml, idx);
        appendedSi.push(siXml);
      }
      totalCount += 1;
      targetMap.set(cellKey, idx);
    }
    cellTargetIndex.set(sheetIndex, targetMap);
  }

  // Patch xl/sharedStrings.xml with appended <si> entries and updated counts.
  const openEnd = findTagEnd(sstXml, sstElement.start);
  if (openEnd < 0) return false;
  const isSelfClosing = sstXml.charCodeAt(openEnd - 1) === 47;
  let openTag = sstXml.slice(sstElement.start, openEnd + 1);
  if (isSelfClosing) {
    openTag = `${openTag.slice(0, -2)}>`;
  }
  openTag = setAttribute(openTag, 'count', String(totalCount));
  openTag = setAttribute(openTag, 'uniqueCount', String(nextSiIndex));

  const newSstXml = isSelfClosing
    ? sstXml.slice(0, sstElement.start) + openTag + appendedSi.join('') + '</sst>' + sstXml.slice(openEnd + 1)
    : sstXml.slice(0, sstElement.start) +
      openTag +
      sstElement.body +
      appendedSi.join('') +
      sstXml.slice(sstElement.end - '</sst>'.length);

  archive['xl/sharedStrings.xml'] = strToU8(newSstXml);

  // Patch each affected worksheet so rich-text cells point to their new <si> index.
  const parts = sheetPartPaths(archive);
  let patchedAny = false;
  for (const [sheetIndex, targetMap] of cellTargetIndex) {
    const partPath = parts[sheetIndex];
    if (partPath === undefined) continue;
    const sheetBytes = archive[partPath];
    if (sheetBytes === undefined) continue;
    const sheetXml = strFromU8(sheetBytes);
    assertXmlBudget(sheetXml, partPath);

    let out = '';
    let cursor = 0;
    const tagPattern = /<(?:\w+:)?c(?=[\s/>])/g;
    for (let match = tagPattern.exec(sheetXml); match !== null; match = tagPattern.exec(sheetXml)) {
      const openingEnd = findTagEnd(sheetXml, tagPattern.lastIndex);
      if (openingEnd < 0) break;
      const opening = sheetXml.slice(match.index, openingEnd + 1);
      const ref = attributeOf(opening, 'r')?.toUpperCase();
      const siIndex = ref === undefined ? undefined : targetMap.get(ref);
      const selfClosing = sheetXml.charCodeAt(openingEnd - 1) === 47;
      const elemEnd = selfClosing ? openingEnd + 1 : sheetXml.indexOf('</c>', openingEnd + 1) + 4;
      if (!selfClosing && elemEnd < 4) break;
      tagPattern.lastIndex = elemEnd;

      if (siIndex === undefined) continue;

      let nextOpen = selfClosing ? `${opening.slice(0, -2)}>` : opening;
      nextOpen = setAttribute(nextOpen, 't', 's');
      out += sheetXml.slice(cursor, match.index);
      out += `${nextOpen}<v>${String(siIndex)}</v></c>`;
      cursor = elemEnd;
      patchedAny = true;
    }

    if (cursor > 0) {
      out += sheetXml.slice(cursor);
      archive[partPath] = strToU8(out);
    }
  }

  return patchedAny;
}
