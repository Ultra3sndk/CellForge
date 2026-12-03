/**
 * The IPC path allowlist.
 *
 * A path reaches the disk only when the main process put it on this list first,
 * and read vs. workbook-write vs. CSV-write permissions stay strictly isolated.
 * These tests pin that contract without spinning up Electron.
 */

import path from 'node:path';

import { afterEach, describe, expect, it } from 'vitest';

import {
  allowPath,
  allowPaths,
  allowReadPath,
  allowReadPaths,
  allowWritePath,
  clearAllowedPaths,
  isPathAllowed,
  isReadablePath,
  isWritablePath,
  normalizeAllowedPath,
  requireAllowedPath,
  requireReadablePath,
  requireWritablePath,
} from '../src/main/allowed-paths.js';

afterEach(() => {
  clearAllowedPaths();
});

describe('normalizeAllowedPath', () => {
  it('accepts an absolute path and resolves `.` segments', () => {
    const absolute = path.join(path.resolve('/tmp'), 'budget.xlsx');
    expect(normalizeAllowedPath(path.join(absolute, '..', 'budget.xlsx'))).toBe(absolute);
  });

  it('rejects a relative path, an empty string, a NUL byte, and a non-string', () => {
    expect(normalizeAllowedPath('relatif.xlsx')).toBeUndefined();
    expect(normalizeAllowedPath('')).toBeUndefined();
    expect(normalizeAllowedPath(path.resolve('/tmp/budget.xlsx') + '\0.txt')).toBeUndefined();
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
    expect(() => requireAllowedPath(path.resolve('/tmp/ok.xlsx') + '\0')).toThrow(/absolute/i);
  });
});

describe('read and write permission separation', () => {
  it('grants read-only access with allowReadPath and never authorizes writes', () => {
    const target = path.resolve('/tmp/recent.xlsx');
    expect(allowReadPath(target)).toBe(target);

    expect(isReadablePath(target)).toBe(true);
    expect(requireReadablePath(target)).toBe(target);
    expect(isWritablePath(target, 'workbook')).toBe(false);
    expect(isWritablePath(target, 'csv')).toBe(false);
    expect(() => requireWritablePath(target, 'workbook')).toThrow(/not authorized/i);
    expect(() => requireWritablePath(target, 'csv')).toThrow(/workbook files|not authorized/i);
  });

  it('grants read-only access for batches via allowReadPaths', () => {
    const a = path.resolve('/tmp/r1.xlsx');
    const b = path.resolve('/tmp/r2.xlsm');
    allowReadPaths([a, b, 'relative.xlsx']);

    expect(isReadablePath(a)).toBe(true);
    expect(isReadablePath(b)).toBe(true);
    expect(isWritablePath(a, 'workbook')).toBe(false);
    expect(isWritablePath(b, 'workbook')).toBe(false);
  });

  it('never authorizes workbook writes for macro-enabled or CSV files', () => {
    for (const file of ['macros.xlsm', 'binary.xlsb', 'template.xltm', 'addin.xlam', 'data.csv', 'notes.txt', 'rows.tsv']) {
      const target = path.resolve('/tmp', file);
      expect(allowPath(target)).toBe(target);
      expect(isReadablePath(target)).toBe(true);
      expect(requireReadablePath(target)).toBe(target);
      expect(isWritablePath(target, 'workbook')).toBe(false);
      expect(allowWritePath(target, 'workbook')).toBeUndefined();
      expect(() => requireWritablePath(target, 'workbook')).toThrow(/macro-enabled or text/i);
    }
  });

  it('keeps workbook writes and CSV writes strictly separate', () => {
    const workbook = path.resolve('/tmp/budget.xlsx');
    const csv = path.resolve('/tmp/export.csv');

    expect(allowPath(workbook)).toBe(workbook);
    expect(requireWritablePath(workbook, 'workbook')).toBe(workbook);
    expect(isWritablePath(workbook, 'csv')).toBe(false);
    expect(allowWritePath(workbook, 'csv')).toBeUndefined();
    expect(() => requireWritablePath(workbook, 'csv')).toThrow(/workbook files/i);

    expect(allowWritePath(csv, 'csv')).toBe(csv);
    expect(requireWritablePath(csv, 'csv')).toBe(csv);
    expect(isWritablePath(csv, 'workbook')).toBe(false);
    expect(() => requireWritablePath(csv, 'workbook')).toThrow(/macro-enabled or text/i);

    const pdf = path.resolve('/tmp/export.pdf');
    expect(allowWritePath(pdf, 'pdf')).toBe(pdf);
    expect(requireWritablePath(pdf, 'pdf')).toBe(pdf);
    expect(isWritablePath(pdf, 'workbook')).toBe(false);
    expect(isWritablePath(pdf, 'csv')).toBe(false);
    expect(allowWritePath(workbook, 'pdf')).toBeUndefined();
    expect(allowWritePath(csv, 'pdf')).toBeUndefined();
    expect(() => requireWritablePath(workbook, 'pdf')).toThrow(/workbook or text/i);
    expect(() => requireWritablePath(csv, 'pdf')).toThrow(/workbook or text/i);
  });

  it('refuses NUL bytes in allowReadPath and allowWritePath', () => {
    const poisoned = path.resolve('/tmp/budget.xlsx') + '\0';
    expect(allowReadPath(poisoned)).toBeUndefined();
    expect(allowWritePath(poisoned, 'workbook')).toBeUndefined();
    expect(allowWritePath(path.resolve('/tmp/out.csv') + '\0', 'csv')).toBeUndefined();
  });
});
