/**
 * Allowlist of file paths the renderer may open or overwrite through IPC.
 *
 * A compromised renderer must not become a primitive that reads or writes any
 * path on the machine, nor overwrite a macro-enabled workbook (`.xlsm`) or an
 * imported CSV in place. Read and write permissions are tracked separately, and
 * workbook writes are tracked separately from CSV exports.
 *
 * Paths enter these sets only when the main process itself chose them: a native
 * dialog, a recent-files entry it already remembered, crash recovery, or a
 * workbook the operating system asked the application to open.
 */

import path from 'node:path';

/** Extensions whose macros this writer cannot keep; never writable in place. */
const MACRO_ENABLED = /\.(xlsm|xlsb|xltm|xlam)$/i;

/** Extensions of text/CSV imports; never writable as workbooks. */
const TEXT_IMPORT = /\.(csv|txt|tsv)$/i;

/** Workbook extensions; never writable through CSV export. */
const WORKBOOK_EXTENSIONS = /\.(xlsx|xlsm|xlsb|xltx|xltm|xlam)$/i;

/** Which write channel an allowlist entry authorizes. */
export type WriteTarget = 'workbook' | 'csv' | 'pdf';

/** Absolute paths the renderer may read through IPC. */
const readable = new Set<string>();
/** Absolute paths the renderer may overwrite as a workbook through `saveFile`. */
const writableWorkbooks = new Set<string>();
/** Absolute paths the renderer may overwrite as CSV through `exportCsv`. */
const writableCsv = new Set<string>();
/** Absolute paths the renderer may overwrite as PDF through `exportPdf`. */
const writablePdf = new Set<string>();

/**
 * Reports whether a path points to a macro-enabled workbook format that must
 * never be overwritten in place by the plain `.xlsx` writer.
 *
 * @param filePath Filesystem path.
 * @returns `true` when the path carries a macro-enabled extension.
 */
export function isMacroWorkbookPath(filePath: string): boolean {
  return MACRO_ENABLED.test(filePath);
}

/**
 * Reports whether a path may be written by `saveFile` as a workbook.
 *
 * Macro-enabled workbooks and CSV/text files are refused so a compromised
 * renderer cannot drop macros or clobber a source CSV.
 *
 * @param filePath Filesystem path.
 * @returns `true` when the extension is safe for workbook writes.
 */
export function isWritableWorkbookPath(filePath: string): boolean {
  return !MACRO_ENABLED.test(filePath) && !TEXT_IMPORT.test(filePath);
}

/**
 * Normalizes a candidate path for allowlist membership.
 *
 * @param filePath Path claimed by the caller.
 * @returns Absolute resolved path, or `undefined` when the value is not a usable path.
 */
export function normalizeAllowedPath(filePath: unknown): string | undefined {
  if (typeof filePath !== 'string' || filePath.trim() === '') return undefined;
  if (filePath.includes('\0')) return undefined;
  if (!path.isAbsolute(filePath)) return undefined;
  return path.resolve(filePath);
}

/**
 * Records a path as readable through IPC without granting write permission.
 *
 * @param filePath Absolute path to allow for reading.
 * @returns The normalized path, or `undefined` when the value was rejected.
 */
export function allowReadPath(filePath: unknown): string | undefined {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) return undefined;
  readable.add(normalized);
  return normalized;
}

/**
 * Records several vetted paths as readable at once.
 *
 * @param filePaths Paths to allow for reading.
 */
export function allowReadPaths(filePaths: readonly unknown[]): void {
  for (const filePath of filePaths) allowReadPath(filePath);
}

/**
 * Records a path as writable for either workbook saves or CSV exports.
 *
 * Workbook writes refuse macro-enabled and text extensions; CSV writes refuse
 * workbook extensions. A path authorized for writing is also readable.
 *
 * @param filePath Absolute path chosen by the main process.
 * @param target Write channel (`'workbook'` or `'csv'`).
 * @returns The normalized path, or `undefined` when rejected.
 */
export function allowWritePath(filePath: unknown, target: WriteTarget = 'workbook'): string | undefined {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) return undefined;
  if (target === 'workbook') {
    if (!isWritableWorkbookPath(normalized)) return undefined;
    writableWorkbooks.add(normalized);
    readable.add(normalized);
    return normalized;
  }
  if (target === 'pdf') {
    if (WORKBOOK_EXTENSIONS.test(normalized) || TEXT_IMPORT.test(normalized)) return undefined;
    writablePdf.add(normalized);
    readable.add(normalized);
    return normalized;
  }
  if (WORKBOOK_EXTENSIONS.test(normalized)) return undefined;
  writableCsv.add(normalized);
  readable.add(normalized);
  return normalized;
}

/**
 * Records a vetted workbook path.
 *
 * Grants read permission unconditionally, and also grants workbook write
 * permission when the extension is safe to overwrite in place (plain `.xlsx`,
 * never `.xlsm`/`.xlsb`/`.xltm`/`.xlam` or `.csv`/`.txt`/`.tsv`). Never grants
 * CSV export write permission.
 *
 * @param filePath Absolute path to allow for later IPC calls.
 * @returns The normalized path, or `undefined` when the value was rejected.
 */
export function allowPath(filePath: unknown): string | undefined {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) return undefined;
  readable.add(normalized);
  if (isWritableWorkbookPath(normalized)) writableWorkbooks.add(normalized);
  return normalized;
}

/**
 * Records several vetted paths at once.
 *
 * @param filePaths Paths to allow.
 */
export function allowPaths(filePaths: readonly unknown[]): void {
  for (const filePath of filePaths) allowPath(filePath);
}

/**
 * Reports whether a path may be read through IPC.
 *
 * @param filePath Path claimed by the renderer.
 * @returns `true` when the path is absolute and authorized for reading.
 */
export function isReadablePath(filePath: unknown): boolean {
  const normalized = normalizeAllowedPath(filePath);
  return normalized !== undefined && readable.has(normalized);
}

/**
 * Reports whether a path may be overwritten through IPC for the given target.
 *
 * @param filePath Path claimed by the renderer.
 * @param target Write channel (`'workbook'` or `'csv'`).
 * @returns `true` when authorized for that write channel.
 */
export function isWritablePath(filePath: unknown, target: WriteTarget = 'workbook'): boolean {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) return false;
  if (target === 'workbook') return isWritableWorkbookPath(normalized) && writableWorkbooks.has(normalized);
  if (target === 'pdf') return !WORKBOOK_EXTENSIONS.test(normalized) && !TEXT_IMPORT.test(normalized) && writablePdf.has(normalized);
  return !WORKBOOK_EXTENSIONS.test(normalized) && writableCsv.has(normalized);
}

/**
 * Reports whether a path is on the allowlist (at least readable).
 *
 * @param filePath Path claimed by the renderer.
 * @returns `true` when the path is absolute and previously allowed.
 */
export function isPathAllowed(filePath: unknown): boolean {
  return isReadablePath(filePath);
}

/**
 * Returns a readable path or throws when the renderer asked for one it must not read.
 *
 * @param filePath Path claimed by the renderer.
 * @returns The normalized absolute path.
 * @throws Error when the path is missing, relative, contains NUL, or is not readable.
 */
export function requireReadablePath(filePath: unknown): string {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) {
    throw new Error('Path rejected: expected an absolute filesystem path');
  }
  if (!readable.has(normalized)) {
    throw new Error('Path rejected: not opened through a dialog, recent list, or OS handoff');
  }
  return normalized;
}

/**
 * Returns a writable path or throws when the renderer asked for one it must not overwrite.
 *
 * @param filePath Path claimed by the renderer.
 * @param target Write channel (`'workbook'` or `'csv'`).
 * @returns The normalized absolute path.
 * @throws Error when the path is invalid, has a disallowed extension, or is not writable.
 */
export function requireWritablePath(filePath: unknown, target: WriteTarget = 'workbook'): string {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) {
    throw new Error('Path rejected: expected an absolute filesystem path');
  }
  if (target === 'workbook') {
    if (!isWritableWorkbookPath(normalized)) {
      throw new Error('Path rejected: macro-enabled or text files cannot be overwritten as workbooks');
    }
    if (!writableWorkbooks.has(normalized)) {
      throw new Error('Path rejected: not authorized for workbook writes');
    }
    return normalized;
  }
  if (target === 'pdf') {
    if (WORKBOOK_EXTENSIONS.test(normalized) || TEXT_IMPORT.test(normalized)) {
      throw new Error('Path rejected: workbook or text files cannot be overwritten by a PDF export');
    }
    if (!writablePdf.has(normalized)) {
      throw new Error('Path rejected: not authorized for PDF writes');
    }
    return normalized;
  }
  if (WORKBOOK_EXTENSIONS.test(normalized)) {
    throw new Error('Path rejected: workbook files cannot be overwritten by a CSV export');
  }
  if (!writableCsv.has(normalized)) {
    throw new Error('Path rejected: not authorized for CSV writes');
  }
  return normalized;
}

/**
 * Returns a vetted path or throws when the renderer asked for one it must not touch.
 *
 * @param filePath Path claimed by the renderer.
 * @returns The normalized absolute path.
 * @throws Error when the path is missing, relative, or not on the allowlist.
 */
export function requireAllowedPath(filePath: unknown): string {
  return requireReadablePath(filePath);
}

/**
 * Empties the allowlists.
 *
 * Reserved for tests so one case cannot leak membership into the next.
 */
export function clearAllowedPaths(): void {
  readable.clear();
  writableWorkbooks.clear();
  writableCsv.clear();
  writablePdf.clear();
}
