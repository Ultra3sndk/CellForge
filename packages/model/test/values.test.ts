import { describe, expect, it } from 'vitest';

import {
  EXCEL_ERROR_VALUES,
  cellDisplayText,
  cellNumericValue,
  inferCellType,
  isErrorValue,
  toCellModel,
} from '../src/index.js';

describe('isErrorValue', () => {
  it('recognizes every Excel error token', () => {
    for (const token of EXCEL_ERROR_VALUES) {
      expect(isErrorValue(token), token).toBe(true);
    }
  });

  it('rejects non-error strings and non-strings', () => {
    for (const value of ['', '#ERROR!', '#n/a', '#REF', 'error', 0, null, undefined, true, {}]) {
      expect(isErrorValue(value), String(value)).toBe(false);
    }
  });
});

describe('inferCellType', () => {
  it('maps empty, primitive, and error values', () => {
    expect(inferCellType(null)).toBeUndefined();
    expect(inferCellType(undefined)).toBeUndefined();
    expect(inferCellType('')).toBe('s');
    expect(inferCellType('hello')).toBe('s');
    expect(inferCellType('#DIV/0!')).toBe('e');
    expect(inferCellType('#N/A')).toBe('e');
    expect(inferCellType(0)).toBe('n');
    expect(inferCellType(-42.5)).toBe('n');
    expect(inferCellType(true)).toBe('b');
    expect(inferCellType(false)).toBe('b');
  });

  it('rejects Date instances, non-finite numbers, and unsupported types', () => {
    expect(() => inferCellType(new Date())).toThrow(TypeError);
    expect(() => inferCellType(Number.NaN)).toThrow(TypeError);
    expect(() => inferCellType(Number.POSITIVE_INFINITY)).toThrow(TypeError);
    expect(() => inferCellType(Number.NEGATIVE_INFINITY)).toThrow(TypeError);
    expect(() => inferCellType({})).toThrow(TypeError);
    expect(() => inferCellType([])).toThrow(TypeError);
    expect(() => inferCellType(() => 1)).toThrow(TypeError);
  });
});

describe('toCellModel', () => {
  it('returns undefined for null and undefined', () => {
    expect(toCellModel(null)).toBeUndefined();
    expect(toCellModel(undefined)).toBeUndefined();
  });

  it('builds typed cells with optional format and style index', () => {
    expect(toCellModel(12.5)).toEqual({ t: 'n', v: 12.5 });
    expect(toCellModel('')).toEqual({ t: 's', v: '' });
    expect(toCellModel('ok', { s: 2 })).toEqual({ t: 's', v: 'ok', s: 2 });
    expect(toCellModel(true, { z: 'General', s: 1 })).toEqual({ t: 'b', v: true, z: 'General', s: 1 });
    expect(toCellModel('#VALUE!')).toEqual({ t: 'e', v: '#VALUE!' });
  });
});

describe('cellDisplayText', () => {
  it('prefers cached display text w, then formats the raw value', () => {
    expect(cellDisplayText(undefined)).toBe('');
    expect(cellDisplayText({ t: 'z', s: 1 })).toBe('');
    expect(cellDisplayText({ t: 'n', f: 'A1+1' })).toBe('');
    expect(cellDisplayText({ t: 'n', v: 1234.5, w: '1 234,50' })).toBe('1 234,50');
    expect(cellDisplayText({ t: 'n', v: 42 })).toBe('42');
    expect(cellDisplayText({ t: 's', v: 'abc' })).toBe('abc');
    expect(cellDisplayText({ t: 'b', v: true })).toBe('TRUE');
    expect(cellDisplayText({ t: 'b', v: false })).toBe('FALSE');
    expect(cellDisplayText({ t: 'e', v: '#REF!' })).toBe('#REF!');
  });
});

describe('cellNumericValue', () => {
  it('extracts numeric values from numbers and dates and ignores everything else', () => {
    expect(cellNumericValue(undefined)).toBeUndefined();
    expect(cellNumericValue({ t: 'z', s: 1 })).toBeUndefined();
    expect(cellNumericValue({ t: 'n', f: 'SUM(A1:A2)' })).toBeUndefined();
    expect(cellNumericValue({ t: 'n', v: 3.14 })).toBe(3.14);
    expect(cellNumericValue({ t: 'd', v: 45292 })).toBe(45292);
    expect(cellNumericValue({ t: 's', v: '123' })).toBeUndefined();
    expect(cellNumericValue({ t: 'b', v: true })).toBeUndefined();
    expect(cellNumericValue({ t: 'e', v: '#N/A' })).toBeUndefined();
  });
});
