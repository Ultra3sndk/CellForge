import { describe, expect, it } from 'vitest';

import { cloneStyle, createStyleTable, getStyleAt, internStyle, resolveStyle, styleKey } from '@cellforge/model';
import { createEmptyWorkbook } from '@cellforge/model';
import type { CellStyleModel } from '@cellforge/model';

describe('style table', () => {
  it('starts with the default record at index 0', () => {
    const table = createStyleTable();
    expect(table.cellXfs).toHaveLength(1);
    expect(table.cellXfs[0]).toEqual({});
    expect(internStyle(table, {})).toBe(0);
  });

  it('interning the same style twice yields one record', () => {
    const table = createStyleTable();
    const bold = { font: { bold: true, size: 11 } };
    const first = internStyle(table, bold);
    const second = internStyle(table, { font: { size: 11, bold: true } });
    expect(first).toBe(second);
    expect(table.cellXfs).toHaveLength(2);
  });

  it('distinguishes styles that differ in any field', () => {
    const table = createStyleTable();
    const base = internStyle(table, { font: { bold: true }, alignment: { horizontal: 'center' } });
    const otherAlignment = internStyle(table, { font: { bold: true }, alignment: { horizontal: 'right' } });
    const otherBorder = internStyle(table, { font: { bold: true }, border: { top: { style: 'thin' } } });
    expect(new Set([base, otherAlignment, otherBorder]).size).toBe(3);
  });

  it('keeps its own copy so later mutation cannot corrupt an index', () => {
    const table = createStyleTable();
    const style: CellStyleModel = { font: { bold: true } };
    const index = internStyle(table, style);
    style.font!.bold = false;
    style.font = { size: 20 };
    expect(table.cellXfs[index]).toEqual({ font: { bold: true } });
    expect(styleKey(table.cellXfs[index]!)).toBe(styleKey({ font: { bold: true } }));
  });

  it('reads records by index and tolerates a missing index', () => {
    const table = createStyleTable();
    const index = internStyle(table, { fill: { pattern: 'solid', fgColor: 'FFFF0000' } });
    expect(getStyleAt(table, index)?.fill?.fgColor).toBe('FFFF0000');
    expect(getStyleAt(table, undefined)).toBeUndefined();
    expect(getStyleAt(table, 999)).toBeUndefined();
  });

  it('resolves a cell style down to the default record', () => {
    const workbook = createEmptyWorkbook();
    expect(resolveStyle(workbook, undefined)).toEqual({});
    expect(resolveStyle(workbook, 42)).toEqual({});
  });

  it('copies styles deeply', () => {
    const style = { font: { bold: true }, border: { top: { style: 'thin', color: 'FF000000' } } };
    const copy = cloneStyle(style);
    copy.font!.bold = false;
    copy.border!.top!.style = 'thick';
    expect(style.font.bold).toBe(true);
    expect(style.border.top.style).toBe('thin');
  });

  it('distinguishes the diagonal from its two directions', () => {
    const edge = { diagonal: { style: 'thin' } };
    const up = styleKey({ border: { ...edge, diagonalUp: true } });
    const down = styleKey({ border: { ...edge, diagonalDown: true } });
    const both = styleKey({ border: { ...edge, diagonalUp: true, diagonalDown: true } });

    expect(new Set([up, down, both]).size).toBe(3);
    expect(up).not.toBe(styleKey({ border: edge }));
  });

  it('distinguishes the alignment attributes the file stores beyond position', () => {
    const keys = [
      styleKey({ alignment: { textRotation: 45 } }),
      styleKey({ alignment: { indent: 1 } }),
      styleKey({ alignment: { shrinkToFit: true } }),
      styleKey({ alignment: { readingOrder: 2 } }),
      styleKey({ alignment: { wrapText: true } }),
    ];

    expect(new Set(keys).size).toBe(keys.length);
  });

  it('copies the diagonal directions so an edit cannot leak back', () => {
    const style: CellStyleModel = { border: { diagonal: { style: 'thin' }, diagonalUp: true } };
    const copy = cloneStyle(style);
    copy.border!.diagonalDown = true;

    expect(style.border!.diagonalDown).toBeUndefined();
    expect(copy.border!.diagonalUp).toBe(true);
  });
});
