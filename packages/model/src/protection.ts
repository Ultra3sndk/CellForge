/**
 * Interactive worksheet protection helpers (`SheetModel.protection`).
 *
 * Implements Excel's standard ECMA-376 legacy 16-bit XOR sheet password hash
 * (`0xCE4B`) so protected sheets authored in CellForge can be unlocked with the
 * exact same password in Microsoft Excel, LibreOffice Calc, and openpyxl.
 */

import { forEachCellInRange, normalizeRange, toCellKey, type CellKey, type CellRange } from './address.js';
import { internStyle, patchStyle, resolveStyle } from './styles.js';
import type { SheetModel, SheetProtectionModel, WorkbookModel } from './types.js';

/**
 * Computes Excel's standard ECMA-376 16-bit XOR hash for a worksheet password.
 *
 * Matches MS-OFFCRYPTO / ECMA-376 Part 1 §18.3.1.85 (`password` attribute on
 * `<sheetProtection>`) and `openpyxl.worksheet.protection.hash_password`.
 */
export function hashSheetPassword(password: string): string {
  if (password.length === 0) return '';
  let hash = 0;
  for (let index = password.length - 1; index >= 0; index -= 1) {
    const code = password.charCodeAt(index) & 0xff;
    hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff);
    hash ^= code;
  }
  hash = ((hash >> 14) & 0x01) | ((hash << 1) & 0x7fff);
  hash ^= password.length & 0xffff;
  hash ^= 0xce4b;
  return hash.toString(16).toUpperCase().padStart(4, '0');
}

/** Deep-clones a worksheet protection configuration. */
export function cloneSheetProtection(protection: SheetProtectionModel): SheetProtectionModel {
  return { ...protection };
}

/** Verifies whether `password` unlocks a protected worksheet configuration. */
export function verifySheetPassword(protection: SheetProtectionModel | undefined, password: string): boolean {
  if (protection === undefined || !protection.sheet) return true;
  if (protection.passwordHash === undefined || protection.passwordHash === '') return true;
  return hashSheetPassword(password) === protection.passwordHash.toUpperCase().padStart(4, '0');
}

/** Options accepted by {@link protectSheet}. */
export type ProtectSheetOptions = Omit<SheetProtectionModel, 'sheet' | 'passwordHash'> & {
  password?: string;
};

/** Applies interactive worksheet protection to `sheet`. */
export function protectSheet(sheet: SheetModel, options: ProtectSheetOptions = {}): SheetProtectionModel {
  const { password, ...flags } = options;
  const protection: SheetProtectionModel = {
    sheet: true,
    ...flags,
  };
  if (password !== undefined && password.length > 0) {
    protection.passwordHash = hashSheetPassword(password);
  }
  sheet.protection = protection;
  return protection;
}

/**
 * Removes worksheet protection when `password` matches (or when no password hash is set).
 *
 * @returns `true` if protection was removed or already absent, `false` if the password was rejected.
 */
export function unprotectSheet(sheet: SheetModel, password = ''): boolean {
  if (sheet.protection === undefined || !sheet.protection.sheet) {
    sheet.protection = undefined;
    return true;
  }
  if (!verifySheetPassword(sheet.protection, password)) return false;
  sheet.protection = undefined;
  return true;
}

/**
 * Reports whether editing `cellKey` is blocked by active worksheet protection.
 *
 * Per Excel semantics, cells are locked by default (`protection.locked !== false`)
 * when sheet protection is enabled.
 */
export function isCellLocked(workbook: WorkbookModel, sheet: SheetModel, cellKey: CellKey): boolean {
  if (sheet.protection === undefined || !sheet.protection.sheet) return false;
  const cell = sheet.cells.get(cellKey);
  const style = resolveStyle(workbook, cell?.s);
  return style.protection?.locked !== false;
}

/**
 * Sets or clears the `locked` cell protection flag across every cell in `range`.
 */
export function setRangeLocked(
  workbook: WorkbookModel,
  sheet: SheetModel,
  range: CellRange,
  locked: boolean,
): void {
  const normalized = normalizeRange(range);
  forEachCellInRange(normalized, (ref) => {
    const key = toCellKey(ref);
    const existing = sheet.cells.get(key);
    const baseStyle = resolveStyle(workbook, existing?.s);
    const nextStyle = patchStyle(baseStyle, {
      protection: {
        ...baseStyle.protection,
        locked,
      },
    });
    const styleIndex = internStyle(workbook.styles, nextStyle);
    if (existing !== undefined) {
      existing.s = styleIndex;
    } else {
      sheet.cells.set(key, { t: 'z', s: styleIndex });
    }
  });
}
