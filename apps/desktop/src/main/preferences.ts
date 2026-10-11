/**
 * User preferences: recent workbooks and the last window geometry.
 *
 * The file lives in the Electron user-data directory and is written with the
 * same atomic replace as a workbook, so a crash while saving preferences cannot
 * corrupt them.
 */

import path from 'node:path';

import { app } from 'electron';

import type { RecentFile } from '../shared/ipc.cjs';
import { isReadableFile, readFileBytes, writeFileAtomic } from './files.js';

/** How many recent workbooks to remember. */
const RECENT_LIMIT = 10;

/** Window geometry restored on the next launch. */
export interface WindowBounds {
  width: number;
  height: number;
  x?: number;
  y?: number;
}

interface Preferences {
  recentFiles: RecentFile[];
  windowBounds?: WindowBounds;
}

const DEFAULT_PREFERENCES: Preferences = { recentFiles: [] };

let cache: Preferences | undefined;

/**
 * Resolves the preferences file path.
 *
 * @returns Absolute path inside the Electron user-data directory.
 */
function preferencesPath(): string {
  return path.join(app.getPath('userData'), 'preferences.json');
}

/**
 * Reads preferences, falling back to defaults when the file is missing or
 * unreadable. A damaged preferences file must never prevent the app from
 * starting.
 *
 * @returns The current preferences.
 */
export async function loadPreferences(): Promise<Preferences> {
  if (cache !== undefined) return cache;
  try {
    const bytes = await readFileBytes(preferencesPath());
    const parsed: unknown = JSON.parse(new TextDecoder().decode(bytes));
    cache = { ...DEFAULT_PREFERENCES, ...(typeof parsed === 'object' && parsed !== null ? parsed : {}) };
  } catch {
    cache = { ...DEFAULT_PREFERENCES };
  }
  return cache;
}

/**
 * Persists preferences.
 *
 * Preferences are a convenience, never a requirement: a profile directory that
 * cannot be written must not break the application, so a failure is logged and
 * swallowed. The in-memory copy stays authoritative for the running session.
 *
 * @param preferences Values to store.
 */
async function savePreferences(preferences: Preferences): Promise<void> {
  cache = preferences;
  try {
    await writeFileAtomic(preferencesPath(), new TextEncoder().encode(JSON.stringify(preferences, null, 2)));
  } catch (error) {
    console.warn(`Preferences could not be saved: ${error instanceof Error ? error.message : String(error)}`);
  }
}

/**
 * Records a workbook as recently opened and persists the list.
 *
 * @param filePath Path of the workbook.
 */
export async function rememberRecentFile(filePath: string): Promise<void> {
  const preferences = await loadPreferences();
  const entry: RecentFile = {
    path: filePath,
    name: path.basename(filePath),
    openedAt: new Date().toISOString(),
  };
  const others = preferences.recentFiles.filter((file) => file.path !== filePath);
  await savePreferences({ ...preferences, recentFiles: [entry, ...others].slice(0, RECENT_LIMIT) });
}

/**
 * Lists recent workbooks, dropping the ones that have since been deleted or
 * renamed away.
 *
 * @returns Recent entries, most recent first.
 */
export async function listRecentFiles(): Promise<RecentFile[]> {
  const preferences = await loadPreferences();
  const checks = await Promise.all(
    preferences.recentFiles.map(async (file) => ((await isReadableFile(file.path)) ? file : undefined)),
  );
  return checks.filter((file): file is RecentFile => file !== undefined);
}

/**
 * Remembers the window geometry.
 *
 * @param bounds Geometry to store.
 */
export async function rememberWindowBounds(bounds: WindowBounds): Promise<void> {
  const preferences = await loadPreferences();
  await savePreferences({ ...preferences, windowBounds: bounds });
}

/**
 * Returns the stored window geometry.
 *
 * @returns Bounds to restore, or `undefined` on a first launch.
 */
export async function storedWindowBounds(): Promise<WindowBounds | undefined> {
  const preferences = await loadPreferences();
  return preferences.windowBounds;
}
