/**
 * User preferences persistence and validation.
 *
 * Kept free of Electron imports so validation, error tolerance, and concurrent
 * write serialization can be exercised directly in unit tests against a
 * temporary directory.
 */

import path from 'node:path';

import type { RecentFile } from '../shared/ipc.cjs';
import { isReadableFile, readFileBytes, writeFileAtomic } from './files.js';

/** How many recent workbooks to remember. */
const RECENT_LIMIT = 10;

/** Upper bound for reading `preferences.json` so a corrupt file cannot OOM startup. */
const MAX_PREFERENCES_BYTES = 1024 * 1024;

/** Window geometry restored on the next launch. */
export interface WindowBounds {
  width: number;
  height: number;
  x?: number;
  y?: number;
}

/** Display work-area rectangle used to verify restored window bounds remain visible. */
export interface DisplayRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Validated user preferences. */
export interface Preferences {
  recentFiles: RecentFile[];
  windowBounds?: WindowBounds;
}

/** Operations exposed by a preferences store bound to a file path. */
export interface PreferencesStore {
  loadPreferences(): Promise<Preferences>;
  rememberRecentFile(filePath: string): Promise<void>;
  listRecentFiles(): Promise<RecentFile[]>;
  rememberWindowBounds(bounds: WindowBounds): Promise<void>;
  storedWindowBounds(): Promise<WindowBounds | undefined>;
}

/**
 * Reports whether a value is a finite JavaScript number.
 *
 * @param value Candidate value.
 * @returns `true` when `value` is a finite number.
 */
function isFiniteNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

/**
 * Validates a single recent-file entry parsed from JSON.
 *
 * @param value Parsed candidate.
 * @returns A clean `RecentFile`, or `undefined` when malformed.
 */
function parseRecentFile(value: unknown): RecentFile | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const candidate = value as Record<string, unknown>;
  if (typeof candidate.path !== 'string' || candidate.path.trim() === '' || candidate.path.includes('\0')) {
    return undefined;
  }
  if (typeof candidate.name !== 'string' || candidate.name.trim() === '') return undefined;
  if (typeof candidate.openedAt !== 'string') return undefined;
  return {
    path: candidate.path,
    name: candidate.name,
    openedAt: candidate.openedAt,
  };
}

/**
 * Validates window bounds parsed from JSON.
 *
 * `width` and `height` must be finite positive numbers; optional `x` and `y`
 * must both be finite numbers when present.
 *
 * @param value Parsed candidate.
 * @returns Validated bounds, or `undefined` when invalid.
 */
function parseWindowBounds(value: unknown): WindowBounds | undefined {
  if (typeof value !== 'object' || value === null) return undefined;
  const candidate = value as Record<string, unknown>;
  if (!isFiniteNumber(candidate.width) || candidate.width <= 0) return undefined;
  if (!isFiniteNumber(candidate.height) || candidate.height <= 0) return undefined;
  if (candidate.x !== undefined && !isFiniteNumber(candidate.x)) return undefined;
  if (candidate.y !== undefined && !isFiniteNumber(candidate.y)) return undefined;
  return {
    width: candidate.width,
    height: candidate.height,
    ...(candidate.x !== undefined && candidate.y !== undefined ? { x: candidate.x, y: candidate.y } : {}),
  };
}

/**
 * Strictly validates raw JSON data loaded from `preferences.json`.
 *
 * Invalid fields are dropped rather than throwing so a hand-edited or corrupted
 * file (`{"recentFiles": null}`, wrong types, NaN dimensions) never crashes the
 * application at startup.
 *
 * @param raw Arbitrary value returned by `JSON.parse`.
 * @returns Normalized, runtime-valid preferences.
 */
export function parsePreferences(raw: unknown): Preferences {
  if (typeof raw !== 'object' || raw === null) return { recentFiles: [] };
  const candidate = raw as Record<string, unknown>;
  const recentFiles: RecentFile[] = [];
  if (Array.isArray(candidate.recentFiles)) {
    const seen = new Set<string>();
    for (const item of candidate.recentFiles) {
      const entry = parseRecentFile(item);
      if (entry === undefined || seen.has(entry.path)) continue;
      seen.add(entry.path);
      recentFiles.push(entry);
      if (recentFiles.length >= RECENT_LIMIT) break;
    }
  }
  const windowBounds = parseWindowBounds(candidate.windowBounds);
  return windowBounds === undefined ? { recentFiles } : { recentFiles, windowBounds };
}

/**
 * Reports whether stored window coordinates intersect at least one connected display.
 *
 * Prevents restoring a window completely off-screen after an external monitor
 * has been unplugged.
 *
 * @param bounds Candidate window bounds.
 * @param displays Work-area rectangles of connected displays.
 * @returns `true` when `bounds` carries `x`/`y` overlapping at least one display.
 */
export function boundsIntersectAnyDisplay(bounds: WindowBounds, displays: readonly DisplayRect[]): boolean {
  if (bounds.x === undefined || bounds.y === undefined) return false;
  const left = bounds.x;
  const top = bounds.y;
  const right = left + bounds.width;
  const bottom = top + bounds.height;
  return displays.some(
    (area) => left < area.x + area.width && right > area.x && top < area.y + area.height && bottom > area.y,
  );
}

/**
 * Creates a preferences store backed by a JSON file at `resolvePath()`.
 *
 * All reads before cache warm-up and all writes are serialized through a promise
 * queue so concurrent `rememberRecentFile` and `rememberWindowBounds` calls can
 * never overwrite each other's updates.
 *
 * @param resolvePath Returns the absolute path of `preferences.json`.
 * @returns Store API.
 */
export function createPreferencesStore(resolvePath: () => string): PreferencesStore {
  let cache: Preferences | undefined;
  let queue: Promise<void> = Promise.resolve();

  function enqueue<T>(operation: () => Promise<T>): Promise<T> {
    const result = queue.then(operation, operation);
    queue = result.then(
      () => undefined,
      () => undefined,
    );
    return result;
  }

  async function loadUnlocked(): Promise<Preferences> {
    if (cache !== undefined) return cache;
    try {
      const bytes = await readFileBytes(resolvePath(), MAX_PREFERENCES_BYTES);
      const parsed: unknown = JSON.parse(new TextDecoder().decode(bytes));
      cache = parsePreferences(parsed);
    } catch {
      cache = { recentFiles: [] };
    }
    return cache;
  }

  async function saveUnlocked(preferences: Preferences): Promise<void> {
    cache = preferences;
    try {
      await writeFileAtomic(resolvePath(), new TextEncoder().encode(JSON.stringify(preferences, null, 2)));
    } catch (error) {
      console.warn(`Preferences could not be saved: ${error instanceof Error ? error.message : String(error)}`);
    }
  }

  return {
    async loadPreferences(): Promise<Preferences> {
      if (cache !== undefined) return cache;
      return enqueue(loadUnlocked);
    },

    async rememberRecentFile(filePath: string): Promise<void> {
      if (filePath.trim() === '' || filePath.includes('\0')) return;
      await enqueue(async () => {
        const preferences = await loadUnlocked();
        const entry: RecentFile = {
          path: filePath,
          name: path.basename(filePath),
          openedAt: new Date().toISOString(),
        };
        const others = preferences.recentFiles.filter((file) => file.path !== filePath);
        await saveUnlocked({ ...preferences, recentFiles: [entry, ...others].slice(0, RECENT_LIMIT) });
      });
    },

    async listRecentFiles(): Promise<RecentFile[]> {
      const preferences = await this.loadPreferences();
      const checks = await Promise.all(
        preferences.recentFiles.map(async (file) => ((await isReadableFile(file.path)) ? file : undefined)),
      );
      return checks.filter((file): file is RecentFile => file !== undefined);
    },

    async rememberWindowBounds(bounds: WindowBounds): Promise<void> {
      const valid = parseWindowBounds(bounds);
      if (valid === undefined) return;
      await enqueue(async () => {
        const preferences = await loadUnlocked();
        await saveUnlocked({ ...preferences, windowBounds: valid });
      });
    },

    async storedWindowBounds(): Promise<WindowBounds | undefined> {
      const preferences = await this.loadPreferences();
      return preferences.windowBounds;
    },
  };
}
