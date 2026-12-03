/**
 * Theme colours, tints, and the style helpers that edit them.
 */

import { describe, expect, it } from 'vitest';

import {
  DEFAULT_INDEXED_COLORS,
  DEFAULT_THEME_PALETTE,
  applyTint,
  cloneStyle,
  createEmptyWorkbook,
  gradientFill,
  internStyle,
  normalizeThemeColor,
  patchStyle,
  resolveThemeColor,
  resolveWorkbookThemeColor,
  sameThemeColor,
  styleKey,
  themeFill,
  withFontThemeColor,
} from '../src/index.js';

describe('tints', () => {
  it('leaves a colour alone at tint 0 and normalizes its spelling', () => {
    expect(applyTint('#4472c4', 0)).toBe('FF4472C4');
    expect(applyTint('804472C4', 0)).toBe('FF4472C4');
    expect(applyTint('nonsense', 0.5)).toBe('nonsense');
  });

  it('lightens toward white and darkens toward black', () => {
    expect(applyTint('FF4472C4', 1)).toBe('FFFFFFFF');
    expect(applyTint('FF4472C4', -1)).toBe('FF000000');
    const lighter = applyTint('FF4472C4', 0.4);
    const darker = applyTint('FF4472C4', -0.25);
    const red = (value: string): number => parseInt(value.slice(2, 4), 16);
    expect(red(lighter)).toBeGreaterThan(red('FF4472C4'));
    expect(red(darker)).toBeLessThan(red('FF4472C4'));
    // Excel's "Accent 1, lighter 40 %".
    expect(lighter).toBe('FF8FAADC');
  });

  it('keeps greys grey', () => {
    expect(applyTint('FFA5A5A5', 0.5)).toMatch(/^FF(.{2})\1\1$/);
  });
});

describe('theme references', () => {
  it('resolves against the default palette', () => {
    expect(resolveThemeColor({ theme: 1 })).toBe('FF000000');
    expect(resolveThemeColor({ theme: 0 })).toBe('FFFFFFFF');
    expect(resolveThemeColor({ theme: 4 })).toBe('FF4472C4');
    expect(resolveThemeColor({ theme: 12 })).toBeUndefined();
    expect(DEFAULT_THEME_PALETTE).toHaveLength(12);
    expect(DEFAULT_INDEXED_COLORS).toHaveLength(64);
  });

  it('resolves against the workbook theme when it has one', () => {
    const workbook = createEmptyWorkbook();
    expect(resolveWorkbookThemeColor(workbook, { theme: 4 })).toBe('FF4472C4');
    workbook.themePalette = [...DEFAULT_THEME_PALETTE];
    workbook.themePalette[4] = 'FF112233';
    expect(resolveWorkbookThemeColor(workbook, { theme: 4 })).toBe('FF112233');
  });

  it('normalizes and compares', () => {
    expect(normalizeThemeColor({ theme: 4, tint: 0 })).toEqual({ theme: 4 });
    expect(normalizeThemeColor({ theme: 4, tint: 3 })).toEqual({ theme: 4, tint: 1 });
    expect(normalizeThemeColor({ theme: 40 })).toBeUndefined();
    expect(normalizeThemeColor({ theme: 1.5 })).toBeUndefined();
    expect(sameThemeColor({ theme: 4 }, { theme: 4, tint: 0 })).toBe(true);
    expect(sameThemeColor({ theme: 4 }, { theme: 5 })).toBe(false);
    expect(sameThemeColor(undefined, undefined)).toBe(true);
    expect(sameThemeColor({ theme: 4 }, undefined)).toBe(false);
  });
});

describe('style helpers', () => {
  it('builds a themed font, fill and gradient with their resolved values', () => {
    const workbook = createEmptyWorkbook();
    expect(withFontThemeColor(workbook, { bold: true }, { theme: 5 })).toEqual({
      bold: true,
      color: 'FFED7D31',
      colorTheme: { theme: 5 },
    });
    expect(withFontThemeColor(workbook, { bold: true }, { theme: 99 })).toEqual({ bold: true });
    expect(themeFill(workbook, { theme: 4, tint: 0.4 })).toMatchObject({
      pattern: 'solid',
      fgColor: 'FF8FAADC',
      fgTheme: { theme: 4, tint: 0.4 },
    });
    expect(themeFill(workbook, { theme: 99 })).toEqual({});

    const gradient = gradientFill(workbook, {
      degree: 45,
      stops: [
        { position: 2, color: 'FF0000FF' },
        { position: -1, theme: { theme: 4 } },
        { position: 0.5 },
      ],
    });
    // The stop with neither colour nor theme is dropped; the others are clamped and sorted.
    expect(gradient.gradient?.stops).toEqual([
      { position: 0, color: 'FF4472C4', theme: { theme: 4 } },
      { position: 1, color: 'FF0000FF' },
    ]);
    expect(gradient.fgColor).toBe('FF4472C4');
    expect(gradientFill(workbook, { stops: [] })).toEqual({});
  });

  it('drops a stale theme reference when an edit sets a plain colour', () => {
    const workbook = createEmptyWorkbook();
    const base = {
      font: withFontThemeColor(workbook, { bold: true }, { theme: 4 }),
      fill: themeFill(workbook, { theme: 5 }),
      border: { top: { style: 'thin', color: 'FF4472C4', colorTheme: { theme: 4 } } },
    };

    const recoloured = patchStyle(base, {
      font: { color: 'FFFF0000' },
      fill: { fgColor: 'FF00FF00' },
      border: { top: { color: 'FF0000FF' } },
    });

    expect(recoloured.font).toEqual({ bold: true, color: 'FFFF0000' });
    expect(recoloured.fill).toEqual({ pattern: 'solid', fgColor: 'FF00FF00' });
    expect(recoloured.border?.top).toEqual({ style: 'thin', color: 'FF0000FF' });
    // The source is untouched.
    expect(base.font.colorTheme).toEqual({ theme: 4 });
  });

  it('keeps the reference when the patch restates it, and when it changes something else', () => {
    const workbook = createEmptyWorkbook();
    const base = { font: withFontThemeColor(workbook, {}, { theme: 4 }) };

    expect(patchStyle(base, { font: { italic: true } }).font).toMatchObject({ colorTheme: { theme: 4 }, italic: true });
    expect(
      patchStyle(base, { font: withFontThemeColor(workbook, {}, { theme: 6 }) }).font?.colorTheme,
    ).toEqual({ theme: 6 });
  });

  it('drops a gradient when the patch sets a flat fill, and a line style when the underline is turned off', () => {
    const workbook = createEmptyWorkbook();
    const gradient = gradientFill(workbook, {
      stops: [
        { position: 0, color: 'FF000000' },
        { position: 1, color: 'FFFFFFFF' },
      ],
    });
    expect(patchStyle({ fill: gradient }, { fill: { pattern: 'solid', fgColor: 'FFFF0000' } }).fill).toEqual({
      pattern: 'solid',
      fgColor: 'FFFF0000',
    });
    expect(patchStyle({ fill: gradient }, { fill: { pattern: undefined } }).fill?.gradient).toBeDefined();

    const doubled = { font: { underline: true, underlineStyle: 'double' as const } };
    expect(patchStyle(doubled, { font: { underline: false } }).font).toEqual({ underline: false });
    expect(patchStyle(doubled, { font: { underline: true } }).font).toEqual({ underline: true });
    expect(patchStyle(doubled, { font: { bold: true } }).font).toMatchObject({ underlineStyle: 'double' });
  });

  it('interns styles that differ only by theme, vertical alignment or gradient', () => {
    const workbook = createEmptyWorkbook();
    const plain = internStyle(workbook.styles, { font: { color: 'FF4472C4' } });
    const themed = internStyle(workbook.styles, { font: { color: 'FF4472C4', colorTheme: { theme: 4 } } });
    const superscript = internStyle(workbook.styles, { font: { vertAlign: 'superscript' } });
    const subscript = internStyle(workbook.styles, { font: { vertAlign: 'subscript' } });
    const doubled = internStyle(workbook.styles, { font: { underline: true, underlineStyle: 'double' } });
    const single = internStyle(workbook.styles, { font: { underline: true } });

    expect(new Set([plain, themed, superscript, subscript, doubled, single]).size).toBe(6);
    expect(internStyle(workbook.styles, { font: { color: 'FF4472C4', colorTheme: { theme: 4, tint: 0 } } })).toBe(themed);
    expect(styleKey({ fill: { gradient: { stops: [{ position: 0, color: 'FF000000' }] } } })).not.toBe(
      styleKey({ fill: {} }),
    );
  });

  it('clones nested references so an edit cannot reach the original', () => {
    const workbook = createEmptyWorkbook();
    const style = {
      font: withFontThemeColor(workbook, {}, { theme: 4 }),
      fill: gradientFill(workbook, { stops: [{ position: 0, theme: { theme: 5 } }] }),
      border: { left: { style: 'thin', colorTheme: { theme: 4 } } },
    };
    const copy = cloneStyle(style);
    copy.font!.colorTheme!.theme = 9;
    copy.fill!.gradient!.stops[0]!.theme!.theme = 9;
    copy.border!.left!.colorTheme!.theme = 9;

    expect(style.font.colorTheme).toEqual({ theme: 4 });
    expect(style.fill.gradient?.stops[0]?.theme).toEqual({ theme: 5 });
    expect(style.border.left.colorTheme).toEqual({ theme: 4 });
  });

  it('canonicalizes gradient style keys, cleans pattern fields on gradient patch, drops non-finite stops, and clones invalid font theme', () => {
    const workbook = createEmptyWorkbook();
    const g1 = {
      fill: {
        gradient: {
          degree: 90,
          stops: [{ position: 0, color: 'FF000000', theme: { theme: 4 } }],
        },
      },
    };
    const g2 = {
      fill: {
        gradient: {
          stops: [{ theme: { theme: 4, tint: 0 }, color: 'FF000000', position: 0 }],
          type: 'linear' as const,
          degree: 90,
        },
      },
    };
    expect(styleKey(g1)).toBe(styleKey(g2));

    const gradient = gradientFill(workbook, {
      stops: [
        { position: Number.NaN, color: 'FFFF0000' },
        { position: Number.POSITIVE_INFINITY, color: 'FF00FF00' },
        { position: 0.5, color: 'FF0000FF' },
      ],
    });
    expect(gradient.gradient?.stops).toEqual([{ position: 0.5, color: 'FF0000FF' }]);

    const patched = patchStyle(
      { fill: { pattern: 'solid', fgColor: 'FF111111', fgTheme: { theme: 4 }, bgColor: 'FF222222', bgTheme: { theme: 5 } } },
      { fill: gradient },
    );
    expect(patched.fill).toEqual(gradient);
    expect(patched.fill?.pattern).toBeUndefined();
    expect(patched.fill?.bgColor).toBeUndefined();
    expect(patched.fill?.bgTheme).toBeUndefined();
    expect(patched.fill?.fgTheme).toBeUndefined();

    const themedFont = { bold: true, colorTheme: { theme: 4 } };
    const unchanged = withFontThemeColor(workbook, themedFont, { theme: 99 });
    unchanged.colorTheme!.theme = 1;
    expect(themedFont.colorTheme.theme).toBe(4);
  });
});
