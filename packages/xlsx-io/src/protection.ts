/**
 * Stamped worksheet protection (`<sheetProtection>`) OOXML serialization and extraction.
 *
 * Fidelity rule (Invariant #7):
 * - Foreign `<sheetProtection>` elements from Excel stay untouched in
 *   `SheetModel.preservedElements`.
 * - CellForge-authored worksheet protection carries a worksheet `<extLst>` stamp
 *   (`PROTECTION_EXT_URI`) and round-trips into `SheetModel.protection` while
 *   remaining 100% standard ECMA-376 `<sheetProtection>` XML readable by Excel,
 *   LibreOffice Calc, and openpyxl.
 */

import { strFromU8, strToU8 } from 'fflate';
import type { SheetModel, SheetProtectionModel, WorkbookModel } from '@cellforge/model';

import { escapeAttr, insertWorksheetChild, sheetPartPaths } from './package-parts.js';
import { attributeOf, directChildren, findElement } from './xml-text.js';

/** Extension URI marking a worksheet's `<sheetProtection>` as authored by CellForge. */
export const PROTECTION_EXT_URI = '{43656C6C-466F-7267-6500-000000000005}';
const PROTECTION_NS = 'urn:cellforge:protection:1';

/** Reports whether any sheet in `model` carries modelled worksheet protection. */
export function workbookHasSheetProtection(model: WorkbookModel): boolean {
  return model.sheets.some((sheet) => sheet.protection?.sheet === true);
}

/** Serializes a {@link SheetProtectionModel} to a standard ECMA-376 `<sheetProtection .../>` element. */
export function serializeSheetProtection(protection: SheetProtectionModel): string {
  const attrs: string[] = ['sheet="1"'];
  if (protection.passwordHash !== undefined && protection.passwordHash !== '') {
    attrs.push(`password="${escapeAttr(protection.passwordHash.toUpperCase().padStart(4, '0'))}"`);
  }
  // In ECMA-376: `objects` & `scenarios` default to 0 (unprotected); 1 locks them.
  if (protection.allowObjects !== true) attrs.push('objects="1"');
  if (protection.allowScenarios !== true) attrs.push('scenarios="1"');
  // In ECMA-376: action attributes default to 1 (disallowed); 0 explicitly permits the action.
  if (protection.allowFormatCells === true) attrs.push('formatCells="0"');
  if (protection.allowFormatColumns === true) attrs.push('formatColumns="0"');
  if (protection.allowFormatRows === true) attrs.push('formatRows="0"');
  if (protection.allowInsertColumns === true) attrs.push('insertColumns="0"');
  if (protection.allowInsertRows === true) attrs.push('insertRows="0"');
  if (protection.allowDeleteColumns === true) attrs.push('deleteColumns="0"');
  if (protection.allowDeleteRows === true) attrs.push('deleteRows="0"');
  if (protection.allowSort === true) attrs.push('sort="0"');
  if (protection.allowAutoFilter === true) attrs.push('autoFilter="0"');
  if (protection.allowPivotTables === true) attrs.push('pivotTables="0"');
  return `<sheetProtection ${attrs.join(' ')}/>`;
}

/** Parses an ECMA-376 `<sheetProtection .../>` element into a {@link SheetProtectionModel}. */
export function parseSheetProtection(xml: string): SheetProtectionModel | undefined {
  const el = findElement(xml, 'sheetProtection');
  if (el === undefined) return undefined;
  const tag = `<sheetProtection${el.attributes}/>`;
  const sheetAttr = attributeOf(tag, 'sheet');
  if (sheetAttr !== '1' && sheetAttr !== 'true') return undefined;

  const model: SheetProtectionModel = { sheet: true };
  const pw = attributeOf(tag, 'password');
  if (pw !== undefined && pw !== '') model.passwordHash = pw.toUpperCase().padStart(4, '0');
  if (attributeOf(tag, 'objects') !== '1') model.allowObjects = true;
  if (attributeOf(tag, 'scenarios') !== '1') model.allowScenarios = true;
  if (attributeOf(tag, 'formatCells') === '0') model.allowFormatCells = true;
  if (attributeOf(tag, 'formatColumns') === '0') model.allowFormatColumns = true;
  if (attributeOf(tag, 'formatRows') === '0') model.allowFormatRows = true;
  if (attributeOf(tag, 'insertColumns') === '0') model.allowInsertColumns = true;
  if (attributeOf(tag, 'insertRows') === '0') model.allowInsertRows = true;
  if (attributeOf(tag, 'deleteColumns') === '0') model.allowDeleteColumns = true;
  if (attributeOf(tag, 'deleteRows') === '0') model.allowDeleteRows = true;
  if (attributeOf(tag, 'sort') === '0') model.allowSort = true;
  if (attributeOf(tag, 'autoFilter') === '0') model.allowAutoFilter = true;
  if (attributeOf(tag, 'pivotTables') === '0') model.allowPivotTables = true;
  return model;
}

function stripProtectionStampFromExtLst(sheet: SheetModel): boolean {
  const extLists = sheet.preservedElements.get('extLst');
  if (extLists === undefined || extLists.length === 0) return false;
  let found = false;
  const remainingLists: string[] = [];
  for (const listXml of extLists) {
    if (!listXml.includes(PROTECTION_EXT_URI)) {
      remainingLists.push(listXml);
      continue;
    }
    found = true;
    const keptExts: string[] = [];
    for (const child of directChildren(listXml)) {
      const childXml = listXml.slice(child.start, child.end);
      if (child.name === 'ext' && childXml.includes(PROTECTION_EXT_URI)) continue;
      keptExts.push(childXml);
    }
    if (keptExts.length > 0) {
      remainingLists.push(`<extLst>${keptExts.join('')}</extLst>`);
    }
  }
  if (!found) return false;
  if (remainingLists.length === 0) sheet.preservedElements.delete('extLst');
  else sheet.preservedElements.set('extLst', remainingLists);
  return true;
}

/**
 * Lifts CellForge-stamped `<sheetProtection>` elements into `SheetModel.protection`.
 * Foreign unstamped `<sheetProtection>` elements stay byte-for-byte in `preservedElements`.
 */
export function extractSheetProtection(model: WorkbookModel): void {
  for (const sheet of model.sheets) {
    const extLists = sheet.preservedElements.get('extLst') ?? [];
    if (!extLists.some((xml) => xml.includes(PROTECTION_EXT_URI))) continue;
    const protFragments = sheet.preservedElements.get('sheetProtection') ?? [];
    if (protFragments.length === 0) {
      stripProtectionStampFromExtLst(sheet);
      continue;
    }
    const parsed = parseSheetProtection(protFragments[0]!);
    if (parsed !== undefined) {
      sheet.protection = parsed;
      sheet.preservedElements.delete('sheetProtection');
      stripProtectionStampFromExtLst(sheet);
    }
  }
}

/** Writes modelled worksheet protection into an already-decompressed archive. */
export function applySheetProtectionArchive(archive: Record<string, Uint8Array>, model: WorkbookModel): boolean {
  if (!workbookHasSheetProtection(model)) return false;
  const paths = sheetPartPaths(archive);
  let changed = false;

  model.sheets.forEach((sheet, index) => {
    if (sheet.protection === undefined || !sheet.protection.sheet) return;
    const partPath = paths[index];
    if (partPath === undefined) return;
    const raw = archive[partPath];
    if (raw === undefined) return;

    let xml = strFromU8(raw);
    // Replace any pre-existing `<sheetProtection>` so we never emit duplicates.
    const existing = findElement(xml, 'sheetProtection');
    if (existing !== undefined) {
      xml = `${xml.slice(0, existing.start)}${xml.slice(existing.end)}`;
    }
    xml = insertWorksheetChild(xml, 'sheetProtection', serializeSheetProtection(sheet.protection));

    // Attach our worksheet-level stamp inside `<extLst>` so CellForge lifts it cleanly on reload.
    const stampExt = `<ext uri="${PROTECTION_EXT_URI}" xmlns:cf="${PROTECTION_NS}"><cf:sheetProtectionStamped/></ext>`;
    if (!xml.includes(PROTECTION_EXT_URI)) {
      const extLst = directChildren(xml).find((child) => child.name === 'extLst');
      if (extLst !== undefined) {
        const block = xml.slice(extLst.start, extLst.end);
        const closeAt = block.lastIndexOf('</');
        if (closeAt >= 0) {
          xml = `${xml.slice(0, extLst.start)}${block.slice(0, closeAt)}${stampExt}${block.slice(closeAt)}${xml.slice(extLst.end)}`;
        }
      } else {
        xml = insertWorksheetChild(xml, 'extLst', `<extLst>${stampExt}</extLst>`);
      }
    }

    archive[partPath] = strToU8(xml);
    changed = true;
  });

  return changed;
}
