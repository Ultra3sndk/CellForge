/**
 * User preferences: recent workbooks and the last window geometry.
 *
 * The file lives in the Electron user-data directory and is written with the
 * same atomic replace as a workbook, so a crash while saving preferences cannot
 * corrupt them. Validation and serialized persistence live in
 * `preferences-store.ts` so they remain testable without Electron.
 */

import path from 'node:path';

import { app } from 'electron';

import type { RecentFile } from '../shared/ipc.cjs';
import {
  boundsIntersectAnyDisplay,
  createPreferencesStore,
  parsePreferences,
  type DisplayRect,
  type Preferences,
  type PreferencesStore,
  type WindowBounds,
} from './preferences-store.js';

export { boundsIntersectAnyDisplay, createPreferencesStore, parsePreferences };
export type { DisplayRect, Preferences, PreferencesStore, WindowBounds };

const defaultStore = createPreferencesStore(() => path.join(app.getPath('userData'), 'preferences.json'));

/**
 * Reads preferences, falling back to defaults when the file is missing or
 * unreadable. A damaged preferences file must never prevent the app from
 * starting.
 *
 * @returns The current preferences.
 */
export async function loadPreferences(): Promise<Preferences> {
  return defaultStore.loadPreferences();
}

/**
 * Records a workbook as recently opened and persists the list.
 *
 * @param filePath Path of the workbook.
 */
export async function rememberRecentFile(filePath: string): Promise<void> {
  return defaultStore.rememberRecentFile(filePath);
}

/**
 * Lists recent workbooks, dropping the ones that have since been deleted or
 * renamed away.
 *
 * @returns Recent entries, most recent first.
 */
export async function listRecentFiles(): Promise<RecentFile[]> {
  return defaultStore.listRecentFiles();
}

/**
 * Remembers the window geometry.
 *
 * @param bounds Geometry to store.
 */
export async function rememberWindowBounds(bounds: WindowBounds): Promise<void> {
  return defaultStore.rememberWindowBounds(bounds);
}

/**
 * Returns the stored window geometry.
 *
 * @returns Bounds to restore, or `undefined` on a first launch.
 */
export async function storedWindowBounds(): Promise<WindowBounds | undefined> {
  return defaultStore.storedWindowBounds();
}
