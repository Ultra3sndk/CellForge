/**
 * User preferences validation and persistence.
 *
 * A damaged or hand-edited `preferences.json` must never crash startup, and
 * concurrent updates to recent files and window geometry must never overwrite
 * each other.
 */

import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';

import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import {
  boundsIntersectAnyDisplay,
  createPreferencesStore,
  parsePreferences,
} from '../src/main/preferences-store.js';

let directory: string;

beforeEach(async () => {
  directory = await mkdtemp(path.join(tmpdir(), 'cellforge-prefs-'));
});

afterEach(async () => {
  await rm(directory, { recursive: true, force: true });
});

describe('parsePreferences', () => {
  it('returns defaults for null, primitives, and malformed recentFiles values', () => {
    expect(parsePreferences(null)).toEqual({ recentFiles: [] });
    expect(parsePreferences('bad')).toEqual({ recentFiles: [] });
    expect(parsePreferences(42)).toEqual({ recentFiles: [] });
    expect(parsePreferences({ recentFiles: null })).toEqual({ recentFiles: [] });
    expect(parsePreferences({ recentFiles: 'bad' })).toEqual({ recentFiles: [] });
    expect(parsePreferences({ recentFiles: {} })).toEqual({ recentFiles: [] });
  });

  it('filters out invalid entries, deduplicates paths, and caps recentFiles at 10', () => {
    const entries = [
      null,
      'not-an-object',
      { path: 123, name: 'a.xlsx', openedAt: '2026-01-01T00:00:00.000Z' },
      { path: '', name: 'a.xlsx', openedAt: '2026-01-01T00:00:00.000Z' },
      { path: '/tmp/nul\0.xlsx', name: 'nul.xlsx', openedAt: '2026-01-01T00:00:00.000Z' },
      { path: '/tmp/no-name.xlsx', name: '', openedAt: '2026-01-01T00:00:00.000Z' },
      { path: '/tmp/no-date.xlsx', name: 'no-date.xlsx', openedAt: 42 },
      ...Array.from({ length: 12 }, (_, index) => ({
        path: `/tmp/file-${String(index)}.xlsx`,
        name: `file-${String(index)}.xlsx`,
        openedAt: '2026-01-01T00:00:00.000Z',
      })),
      // Duplicate of file-0 should be ignored.
      { path: '/tmp/file-0.xlsx', name: 'file-0.xlsx', openedAt: '2026-02-01T00:00:00.000Z' },
    ];

    const parsed = parsePreferences({ recentFiles: entries });
    expect(parsed.recentFiles).toHaveLength(10);
    expect(parsed.recentFiles[0]?.path).toBe('/tmp/file-0.xlsx');
    expect(parsed.recentFiles[9]?.path).toBe('/tmp/file-9.xlsx');
  });

  it('validates windowBounds strictly', () => {
    expect(parsePreferences({ windowBounds: { width: 1280, height: 820 } }).windowBounds).toEqual({
      width: 1280,
      height: 820,
    });
    expect(parsePreferences({ windowBounds: { width: 1280, height: 820, x: -200, y: 50 } }).windowBounds).toEqual({
      width: 1280,
      height: 820,
      x: -200,
      y: 50,
    });

    // Invalid bounds are dropped cleanly.
    expect(parsePreferences({ windowBounds: null }).windowBounds).toBeUndefined();
    expect(parsePreferences({ windowBounds: { width: 0, height: 800 } }).windowBounds).toBeUndefined();
    expect(parsePreferences({ windowBounds: { width: 800, height: -1 } }).windowBounds).toBeUndefined();
    expect(parsePreferences({ windowBounds: { width: Number.NaN, height: 800 } }).windowBounds).toBeUndefined();
    expect(parsePreferences({ windowBounds: { width: Number.POSITIVE_INFINITY, height: 800 } }).windowBounds).toBeUndefined();
    expect(parsePreferences({ windowBounds: { width: 800, height: 600, x: 'bad', y: 10 } }).windowBounds).toBeUndefined();
    expect(parsePreferences({ windowBounds: { width: 800, height: 600, x: 10, y: Number.NaN } }).windowBounds).toBeUndefined();
  });
});

describe('boundsIntersectAnyDisplay', () => {
  const displays = [
    { x: 0, y: 0, width: 1920, height: 1080 },
    { x: -1440, y: 0, width: 1440, height: 900 },
  ];

  it('accepts bounds intersecting primary or secondary displays', () => {
    expect(boundsIntersectAnyDisplay({ width: 1200, height: 800, x: 100, y: 100 }, displays)).toBe(true);
    expect(boundsIntersectAnyDisplay({ width: 1200, height: 800, x: -1200, y: 50 }, displays)).toBe(true);
  });

  it('rejects off-screen bounds or bounds without coordinates', () => {
    expect(boundsIntersectAnyDisplay({ width: 1200, height: 800 }, displays)).toBe(false);
    expect(boundsIntersectAnyDisplay({ width: 1200, height: 800, x: 2500, y: 100 }, displays)).toBe(false);
    expect(boundsIntersectAnyDisplay({ width: 1200, height: 800, x: -3000, y: 100 }, displays)).toBe(false);
    expect(boundsIntersectAnyDisplay({ width: 1200, height: 800, x: 100, y: 1200 }, displays)).toBe(false);
  });
});

describe('createPreferencesStore', () => {
  it('never crashes when preferences.json contains malformed JSON or wrong field types', async () => {
    const file = path.join(directory, 'preferences.json');
    await writeFile(file, JSON.stringify({ recentFiles: null, windowBounds: 'bad' }), 'utf8');

    const store = createPreferencesStore(() => file);
    expect(await store.listRecentFiles()).toEqual([]);
    expect(await store.storedWindowBounds()).toBeUndefined();

    // Corrupt syntax on disk also falls back cleanly.
    const brokenFile = path.join(directory, 'broken.json');
    await writeFile(brokenFile, '{ invalid json', 'utf8');
    const brokenStore = createPreferencesStore(() => brokenFile);
    expect(await brokenStore.loadPreferences()).toEqual({ recentFiles: [] });
  });

  it('serializes concurrent rememberRecentFile and rememberWindowBounds without losing updates', async () => {
    const file = path.join(directory, 'preferences.json');
    const first = path.join(directory, 'a.xlsx');
    const second = path.join(directory, 'b.xlsx');
    await writeFile(first, 'a');
    await writeFile(second, 'b');

    const store = createPreferencesStore(() => file);
    const bounds = { width: 1100, height: 750, x: 80, y: 60 };

    await Promise.all([
      store.rememberRecentFile(first),
      store.rememberWindowBounds(bounds),
      store.rememberRecentFile(second),
    ]);

    // Verify in-memory state and persisted disk state via a fresh store instance.
    const freshStore = createPreferencesStore(() => file);
    const recent = await freshStore.listRecentFiles();
    expect(recent.map((entry) => entry.path)).toEqual([second, first]);
    expect(await freshStore.storedWindowBounds()).toEqual(bounds);

    const onDisk = JSON.parse(await readFile(file, 'utf8')) as { recentFiles: unknown[]; windowBounds: unknown };
    expect(onDisk.recentFiles).toHaveLength(2);
    expect(onDisk.windowBounds).toEqual(bounds);
  });

  it('drops missing files from listRecentFiles', async () => {
    const file = path.join(directory, 'preferences.json');
    const existing = path.join(directory, 'present.xlsx');
    const missing = path.join(directory, 'gone.xlsx');
    await writeFile(existing, 'ok');

    const store = createPreferencesStore(() => file);
    await store.rememberRecentFile(missing);
    await store.rememberRecentFile(existing);

    const listed = await store.listRecentFiles();
    expect(listed.map((entry) => entry.path)).toEqual([existing]);
  });
});
