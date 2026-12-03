import { describe, expect, it } from 'vitest';

import {
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  columnIndexToName,
  columnNameToIndex,
  forEachCellInRange,
  formatRangeA1,
  normalizeRange,
  parseCellKey,
  parseRange,
  qualifyReference,
  quoteSheetName,
  rangeCellCount,
  rangeContains,
  toCellKey,
} from '@cellforge/model';

describe('column conversion', () => {
  it('maps the boundaries of the sheet', () => {
    expect(columnIndexToName(0)).toBe('A');
    expect(columnIndexToName(25)).toBe('Z');
    expect(columnIndexToName(26)).toBe('AA');
    expect(columnIndexToName(701)).toBe('ZZ');
    expect(columnIndexToName(702)).toBe('AAA');
    expect(columnIndexToName(MAX_COLUMN_INDEX)).toBe('XFD');
  });

  it('round-trips every column name it produces', () => {
    for (const index of [0, 1, 25, 26, 27, 51, 52, 700, 701, 702, 16_382, MAX_COLUMN_INDEX]) {
      expect(columnNameToIndex(columnIndexToName(index))).toBe(index);
    }
  });

  it('rejects column names outside the sheet', () => {
    expect(columnNameToIndex('XFE')).toBeUndefined();
    expect(columnNameToIndex('AAAA')).toBeUndefined();
    expect(columnNameToIndex('')).toBeUndefined();
    expect(columnNameToIndex('A1')).toBeUndefined();
  });

  it('refuses to build a name for an out-of-range index', () => {
    expect(() => columnIndexToName(-1)).toThrow(RangeError);
    expect(() => columnIndexToName(MAX_COLUMN_INDEX + 1)).toThrow(RangeError);
    expect(() => columnIndexToName(1.5)).toThrow(RangeError);
  });
});

describe('cell keys', () => {
  it('builds and parses canonical keys', () => {
    expect(toCellKey({ row: 0, col: 0 })).toBe('A1');
    expect(toCellKey({ row: 6, col: 27 })).toBe('AB7');
    expect(parseCellKey('AB7')).toEqual({ row: 6, col: 27 });
  });

  it('accepts absolute markers and lower case', () => {
    expect(parseCellKey('$A$1')).toEqual({ row: 0, col: 0 });
    expect(parseCellKey('c12')).toEqual({ row: 11, col: 2 });
  });

  it('rejects malformed addresses', () => {
    expect(parseCellKey('A0')).toBeUndefined();
    expect(parseCellKey('A01')).toBeUndefined();
    expect(parseCellKey('$A$01')).toBeUndefined();
    expect(parseCellKey('B002')).toBeUndefined();
    expect(parseCellKey('1A')).toBeUndefined();
    expect(parseCellKey('A')).toBeUndefined();
    expect(parseCellKey('XFE1')).toBeUndefined();
    expect(parseCellKey(`A${MAX_ROW_INDEX + 2}`)).toBeUndefined();
  });

  it('refuses to build a key outside the sheet', () => {
    expect(() => toCellKey({ row: -1, col: 0 })).toThrow(RangeError);
    expect(() => toCellKey({ row: MAX_ROW_INDEX + 1, col: 0 })).toThrow(RangeError);
  });
});

describe('ranges', () => {
  it('parses single cells and rectangles', () => {
    expect(parseRange('B2')).toEqual({ start: { row: 1, col: 1 }, end: { row: 1, col: 1 } });
    expect(parseRange('B2:D4')).toEqual({ start: { row: 1, col: 1 }, end: { row: 3, col: 3 } });
  });

  it('normalizes an inverted range', () => {
    const inverted = parseRange('D4:B2');
    expect(inverted).toEqual({ start: { row: 1, col: 1 }, end: { row: 3, col: 3 } });
    expect(normalizeRange({ start: { row: 9, col: 9 }, end: { row: 1, col: 1 } })).toEqual({
      start: { row: 1, col: 1 },
      end: { row: 9, col: 9 },
    });
  });

  it('rejects malformed ranges', () => {
    expect(parseRange('B2:')).toBeUndefined();
    expect(parseRange('B2:D4:F6')).toBeUndefined();
    expect(parseRange('wide')).toBeUndefined();
  });

  it('measures and tests ranges', () => {
    const range = { start: { row: 1, col: 1 }, end: { row: 2, col: 3 } };
    expect(rangeCellCount(range)).toBe(6);
    expect(rangeContains(range, { row: 1, col: 3 })).toBe(true);
    expect(rangeContains(range, { row: 3, col: 1 })).toBe(false);
  });

  it('walks a range in row-major order and can stop early', () => {
    const visited: string[] = [];
    forEachCellInRange({ start: { row: 0, col: 0 }, end: { row: 1, col: 1 } }, (ref) => {
      visited.push(toCellKey(ref));
    });
    expect(visited).toEqual(['A1', 'B1', 'A2', 'B2']);

    const stopped: string[] = [];
    forEachCellInRange({ start: { row: 0, col: 0 }, end: { row: 9, col: 9 } }, (ref) => {
      stopped.push(toCellKey(ref));
      return stopped.length < 3;
    });
    expect(stopped).toEqual(['A1', 'B1', 'C1']);
  });

  it('formats a single cell range as one address', () => {
    expect(formatRangeA1({ start: { row: 0, col: 0 }, end: { row: 0, col: 0 } })).toBe('A1');
    expect(formatRangeA1({ start: { row: 0, col: 0 }, end: { row: 6, col: 1 } })).toBe('A1:B7');
  });
});

describe('formula references', () => {
  it('leaves plain names unquoted', () => {
    expect(quoteSheetName('Sheet1')).toBe('Sheet1');
    expect(qualifyReference('Sheet1', 'B7')).toBe('Sheet1!B7');
  });

  it('quotes names that need it and doubles apostrophes', () => {
    expect(quoteSheetName('Q1 2026')).toBe("'Q1 2026'");
    expect(quoteSheetName("Bob's sheet")).toBe("'Bob''s sheet'");
    expect(qualifyReference('Q1 2026', 'A1')).toBe("'Q1 2026'!A1");
  });

  it('quotes names colliding with A1 addresses, R1C1 tokens, or booleans', () => {
    for (const ambiguous of ['A1', 'Q1', 'FY2026', 'XFD1048576', 'R1C1', 'RC', 'r2c3', 'R', 'C', 'TRUE', 'FALSE', 'true']) {
      expect(quoteSheetName(ambiguous), ambiguous).toBe(`'${ambiguous}'`);
    }
    expect(quoteSheetName('XFE1')).toBe('XFE1');
    expect(quoteSheetName('A1048577')).toBe('A1048577');
    expect(quoteSheetName('Sheet1')).toBe('Sheet1');
  });
});
