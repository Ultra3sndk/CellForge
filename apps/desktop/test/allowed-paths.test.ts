/**
 * The IPC path allowlist.
 *
 * A path reaches the disk only when the main process put it on this list first.
 * These tests pin that contract without spinning up Electron.
 */

import path from 'node:path';

import { afterEach, describe, expect, it } from 'vitest';

import {
  allowPath,
  allowPaths,
  clearAllowedPaths,
  isPathAllowed,
  normalizeAllowedPath,
  requireAllowedPath,
} from '../src/main/allowed-paths.js';

afterEach(() => {
  clearAllowedPaths();
});

describe('normalizeAllowedPath', () => {
  it('accepts an absolute path and resolves `.` segments', () => {
    const absolute = path.join(path.resolve('/tmp'), 'budget.xlsx');
    expect(normalizeAllowedPath(path.join(absolute, '..', 'budget.xlsx'))).toBe(absolute);
  });

  it('rejects a relative path, an empty string, and a non-string', () => {
    expect(normalizeAllowedPath('relatif.xlsx')).toBeUndefined();
    expect(normalizeAllowedPath('')).toBeUndefined();
    expect(normalizeAllowedPath(null)).toBeUndefined();
    expect(normalizeAllowedPath(42)).toBeUndefined();
  });
});

describe('allowlist membership', () => {
  it('allows only paths the main process recorded', () => {
    const allowed = path.resolve('/tmp/cellforge-allowed.xlsx');
    const stranger = path.resolve('/tmp/cellforge-stranger.xlsx');

    expect(isPathAllowed(allowed)).toBe(false);
    expect(allowPath(allowed)).toBe(allowed);
    expect(isPathAllowed(allowed)).toBe(true);
    expect(isPathAllowed(stranger)).toBe(false);
  });

  it('records several paths at once', () => {
    const first = path.resolve('/tmp/a.xlsx');
    const second = path.resolve('/tmp/b.xlsx');
    allowPaths([first, second, 'relatif.xlsx']);

    expect(isPathAllowed(first)).toBe(true);
    expect(isPathAllowed(second)).toBe(true);
  });

  it('requireAllowedPath returns the path or throws with a clear reason', () => {
    const allowed = path.resolve('/tmp/ok.xlsx');
    allowPath(allowed);

    expect(requireAllowedPath(allowed)).toBe(allowed);
    expect(() => requireAllowedPath(path.resolve('/tmp/non.xlsx'))).toThrow(/not opened/i);
    expect(() => requireAllowedPath('relatif.xlsx')).toThrow(/absolute/i);
  });
});
