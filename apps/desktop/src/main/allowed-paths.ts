/**
 * Allowlist of file paths the renderer may open or overwrite through IPC.
 *
 * A compromised renderer must not become a primitive that reads or writes any
 * path on the machine. Paths enter the set only when the main process itself
 * chose them: a native dialog, a recent-files entry it already remembered, or a
 * workbook the operating system asked the application to open.
 */

import path from 'node:path';

/** Absolute paths the renderer is allowed to touch. */
const allowed = new Set<string>();

/**
 * Normalizes a candidate path for allowlist membership.
 *
 * @param filePath Path claimed by the caller.
 * @returns Absolute resolved path, or `undefined` when the value is not a usable path.
 */
export function normalizeAllowedPath(filePath: unknown): string | undefined {
  if (typeof filePath !== 'string' || filePath.trim() === '') return undefined;
  if (!path.isAbsolute(filePath)) return undefined;
  return path.resolve(filePath);
}

/**
 * Records a path the main process has already vetted.
 *
 * @param filePath Absolute path to allow for later IPC calls.
 * @returns The normalized path, or `undefined` when the value was rejected.
 */
export function allowPath(filePath: unknown): string | undefined {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) return undefined;
  allowed.add(normalized);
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
 * Reports whether a path may be opened or overwritten through IPC.
 *
 * @param filePath Path claimed by the renderer.
 * @returns `true` when the path is absolute and previously allowed.
 */
export function isPathAllowed(filePath: unknown): boolean {
  const normalized = normalizeAllowedPath(filePath);
  return normalized !== undefined && allowed.has(normalized);
}

/**
 * Returns a vetted path or throws when the renderer asked for one it must not touch.
 *
 * @param filePath Path claimed by the renderer.
 * @returns The normalized absolute path.
 * @throws Error when the path is missing, relative, or not on the allowlist.
 */
export function requireAllowedPath(filePath: unknown): string {
  const normalized = normalizeAllowedPath(filePath);
  if (normalized === undefined) {
    throw new Error('Path rejected: expected an absolute filesystem path');
  }
  if (!allowed.has(normalized)) {
    throw new Error('Path rejected: not opened through a dialog, recent list, or OS handoff');
  }
  return normalized;
}

/**
 * Empties the allowlist.
 *
 * Reserved for tests so one case cannot leak membership into the next.
 */
export function clearAllowedPaths(): void {
  allowed.clear();
}
