/**
 * Excel 2010+ in-cell sparklines (`x14:sparklineGroups`) OOXML serialization & extraction.
 *
 * Fidelity rule (CellForge Invariant #7):
 * - Foreign Excel sparkline extensions stay untouched byte-for-byte in `preservedElements`.
 * - CellForge-authored sparklines carry a CellForge ownership marker (`cf:spkOwned`)
 *   and write standard Excel 2010+ `<x14:sparklineGroups>` inside `<extLst>`.
 */

import { strFromU8, strToU8 } from 'fflate';
import {
  nextSparklineId,
  normalizeRgbHex,
  type SparklineModel,
  type SparklineType,
  type WorkbookModel,
} from '@cellforge/model';

import {
  CELLFORGE_EXT_URI,
  CELLFORGE_NS,
  escapeAttr,
  escapeBody,
  insertWorksheetChild,
  sheetPartPaths,
} from './package-parts.js';
import { attributeOf, childElements, decodeText, directChildren, findElement } from './xml-text.js';

const SPARKLINE_EXT_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}';
const NS_X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main';

/** Reports whether any worksheet holds CellForge sparklines. */
export function workbookHasSparklines(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => (sheet.sparklines?.length ?? 0) > 0);
}

function serializeSparklineGroup(sparkline: SparklineModel): string {
  const typeAttr = sparkline.type === 'column' ? ' type="column"' : sparkline.type === 'winLoss' ? ' type="stacked"' : '';
  const markersAttr = sparkline.showMarkers === true ? ' markers="1"' : '';
  const highAttr = sparkline.highPointColor !== undefined ? ' high="1"' : '';
  const lowAttr = sparkline.lowPointColor !== undefined ? ' low="1"' : '';
  const negAttr = sparkline.negativeColor !== undefined ? ' negative="1"' : '';

  const seriesHex = normalizeRgbHex(sparkline.color) ?? '0B6E4F';
  const negHex = normalizeRgbHex(sparkline.negativeColor) ?? 'D14343';
  const highHex = normalizeRgbHex(sparkline.highPointColor) ?? '0B6E4F';
  const lowHex = normalizeRgbHex(sparkline.lowPointColor) ?? 'D14343';

  return (
    `<x14:sparklineGroup${typeAttr}${markersAttr}${highAttr}${lowAttr}${negAttr} displayEmptyCellsAs="gap">` +
    `<x14:colorSeries rgb="FF${escapeAttr(seriesHex)}"/>` +
    `<x14:colorNegative rgb="FF${escapeAttr(negHex)}"/>` +
    `<x14:colorAxis rgb="FF000000"/>` +
    `<x14:colorMarkers rgb="FF${escapeAttr(seriesHex)}"/>` +
    `<x14:colorFirst rgb="FF${escapeAttr(seriesHex)}"/>` +
    `<x14:colorLast rgb="FF${escapeAttr(seriesHex)}"/>` +
    `<x14:colorHigh rgb="FF${escapeAttr(highHex)}"/>` +
    `<x14:colorLow rgb="FF${escapeAttr(lowHex)}"/>` +
    `<x14:sparklines><x14:sparkline>` +
    `<xm:f>${escapeBody(sparkline.dataRange)}</xm:f>` +
    `<xm:sqref>${escapeBody(sparkline.cell)}</xm:sqref>` +
    `</x14:sparkline></x14:sparklines>` +
    `</x14:sparklineGroup>`
  );
}

function parseSparklineGroup(groupXml: string): SparklineModel[] {
  const root = findElement(groupXml, 'sparklineGroup');
  if (root === undefined) return [];
  const rawType = attributeOf(root.attributes, 'type');
  const type: SparklineType = rawType === 'column' ? 'column' : rawType === 'stacked' ? 'winLoss' : 'line';
  const showMarkers = attributeOf(root.attributes, 'markers') === '1';
  const hasHigh = attributeOf(root.attributes, 'high') === '1';
  const hasLow = attributeOf(root.attributes, 'low') === '1';
  const hasNeg = attributeOf(root.attributes, 'negative') === '1';

  const colorOf = (tag: string): string | undefined => {
    const el = findElement(root.body, tag);
    if (el === undefined) return undefined;
    return normalizeRgbHex(attributeOf(el.attributes, 'rgb'));
  };
  const color = colorOf('colorSeries');
  const negativeColor = hasNeg ? colorOf('colorNegative') : undefined;
  const highPointColor = hasHigh ? colorOf('colorHigh') : undefined;
  const lowPointColor = hasLow ? colorOf('colorLow') : undefined;

  const out: SparklineModel[] = [];
  for (const spkXml of childElements(root.body, 'sparkline')) {
    const fEl = findElement(spkXml, 'f');
    const sqEl = findElement(spkXml, 'sqref');
    if (fEl === undefined || sqEl === undefined) continue;
    const dataRange = decodeText(fEl.body).trim();
    const cell = decodeText(sqEl.body).trim().toUpperCase();
    if (dataRange === '' || cell === '') continue;
    out.push({
      id: nextSparklineId(),
      cell,
      dataRange,
      type,
      ...(color === undefined ? {} : { color }),
      ...(negativeColor === undefined ? {} : { negativeColor }),
      ...(highPointColor === undefined ? {} : { highPointColor }),
      ...(lowPointColor === undefined ? {} : { lowPointColor }),
      ...(showMarkers ? { showMarkers: true } : {}),
    });
  }
  return out;
}

function spkFingerprint(sparkline: SparklineModel): string {
  return `${sparkline.cell}|${sparkline.dataRange}|${sparkline.type}`;
}

function appendDirectExt(sheetXml: string, extMarkup: string): string {
  const topExtSpan = directChildren(sheetXml).find((child) => child.name === 'extLst');
  if (topExtSpan !== undefined) {
    const slice = sheetXml.slice(topExtSpan.start, topExtSpan.end);
    const parsed = findElement(slice, 'extLst');
    if (parsed !== undefined) {
      const updated = `<extLst${parsed.attributes}>${parsed.body}${extMarkup}</extLst>`;
      return `${sheetXml.slice(0, topExtSpan.start)}${updated}${sheetXml.slice(topExtSpan.end)}`;
    }
  }
  return insertWorksheetChild(sheetXml, 'extLst', `<extLst>${extMarkup}</extLst>`);
}

/** Writes CellForge-owned sparklines into an unzipped `.xlsx` archive. */
export function applySparklinesArchive(archive: Record<string, Uint8Array>, model: WorkbookModel): boolean {
  if (!workbookHasSparklines(model)) return false;
  const paths = sheetPartPaths(archive);
  let changed = false;

  model.sheets.forEach((sheet, idx) => {
    const list = sheet.sparklines ?? [];
    if (list.length === 0) return;
    const partPath = paths[idx];
    if (partPath === undefined) return;
    const bytes = archive[partPath];
    if (bytes === undefined) return;

    const groupsXml = list.map((s) => serializeSparklineGroup(s)).join('');
    const x14Ext =
      `<ext uri="${SPARKLINE_EXT_URI}" xmlns:x14="${NS_X14}">` +
      `<x14:sparklineGroups xmlns:xm="${NS_XM}">${groupsXml}</x14:sparklineGroups></ext>`;
    const keysXml = list.map((s) => `<cf:spkKey>${escapeBody(spkFingerprint(s))}</cf:spkKey>`).join('');
    const stampExt = `<ext uri="${CELLFORGE_EXT_URI}" xmlns:cf="${CELLFORGE_NS}"><cf:spkOwned>${keysXml}</cf:spkOwned></ext>`;

    let sheetXml = strFromU8(bytes);
    sheetXml = appendDirectExt(sheetXml, `${x14Ext}${stampExt}`);
    archive[partPath] = strToU8(sheetXml);
    changed = true;
  });

  return changed;
}

/** Extracts CellForge-stamped sparklines from `sheet.preservedElements.get('extLst')`. */
export function extractSparklines(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    const extFragments = sheet.preservedElements.get('extLst') ?? [];
    if (extFragments.length === 0) continue;

    const ownedKeys = new Set<string>();
    for (const frag of extFragments) {
      if (!frag.includes(CELLFORGE_EXT_URI) || !frag.includes('spkOwned')) continue;
      for (const keyEl of childElements(frag, 'spkKey')) {
        const parsed = findElement(keyEl, 'spkKey');
        if (parsed !== undefined) ownedKeys.add(decodeText(parsed.body));
      }
    }
    if (ownedKeys.size === 0) continue;

    const lifted: SparklineModel[] = [];
    const keptExtFragments: string[] = [];

    for (const frag of extFragments) {
      const root = findElement(frag, 'extLst');
      if (root === undefined) {
        keptExtFragments.push(frag);
        continue;
      }
      const remainingExts: string[] = [];
      for (const extEl of childElements(root.body, 'ext')) {
        const uri = attributeOf(extEl, 'uri');
        if (uri === CELLFORGE_EXT_URI && extEl.includes('spkOwned')) {
          continue;
        }
        if (uri === SPARKLINE_EXT_URI) {
          const groups = childElements(extEl, 'sparklineGroup');
          const foreignGroups: string[] = [];
          for (const group of groups) {
            const parsed = parseSparklineGroup(group);
            if (parsed.length > 0 && parsed.every((item) => ownedKeys.has(spkFingerprint(item)))) {
              lifted.push(...parsed);
            } else {
              foreignGroups.push(group);
            }
          }
          if (foreignGroups.length > 0) {
            remainingExts.push(
              `<ext uri="${SPARKLINE_EXT_URI}" xmlns:x14="${NS_X14}"><x14:sparklineGroups xmlns:xm="${NS_XM}">${foreignGroups.join('')}</x14:sparklineGroups></ext>`,
            );
          }
          continue;
        }
        remainingExts.push(extEl);
      }
      if (remainingExts.length > 0) {
        keptExtFragments.push(`<extLst${root.attributes}>${remainingExts.join('')}</extLst>`);
      }
    }

    if (lifted.length > 0) {
      sheet.sparklines = [...(sheet.sparklines ?? []), ...lifted];
      if (keptExtFragments.length === 0) sheet.preservedElements.delete('extLst');
      else sheet.preservedElements.set('extLst', keptExtFragments);
    }
  }
}
