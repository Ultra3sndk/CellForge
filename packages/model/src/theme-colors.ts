/**
 * Theme and indexed colours.
 *
 * A file can say "accent 1, 40 % lighter" instead of a value. The model keeps
 * that statement (`ThemeColorModel`) next to the value it resolves to, so a view
 * that knows nothing about themes still draws the right colour and a save writes
 * the reference back rather than a frozen copy. This module is the arithmetic
 * between the two.
 */

import type { ThemeColorModel, WorkbookModel } from './types.js';

/**
 * Office's default theme, in the order styles index it.
 *
 * Light 1, dark 1, light 2, dark 2, accents 1–6, hyperlink, followed hyperlink.
 */
export const DEFAULT_THEME_PALETTE: readonly string[] = [
  'FFFFFFFF',
  'FF000000',
  'FFE7E6E6',
  'FF44546A',
  'FF4472C4',
  'FFED7D31',
  'FFA5A5A5',
  'FFFFC000',
  'FF5B9BD5',
  'FF70AD47',
  'FF0563C1',
  'FF954F72',
];

/** Display names of the twelve theme slots, for a colour picker. */
export const THEME_SLOT_NAMES: readonly string[] = [
  'light1',
  'dark1',
  'light2',
  'dark2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hyperlink',
  'followedHyperlink',
];

/**
 * Excel's legacy indexed palette, entries 0–63.
 *
 * Index 64 is the system foreground and has no value of its own.
 */
export const DEFAULT_INDEXED_COLORS: readonly string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
].map((hex) => `FF${hex}`);

/**
 * Applies a tint to a colour the way Excel does.
 *
 * The colour goes to HLS, its luminance is moved toward white (positive tint)
 * or black (negative tint), and it comes back to RGB.
 *
 * @param argb Colour as `AARRGGBB` or `RRGGBB` hex.
 * @param tint Tint, -1…1.
 * @returns The tinted colour as `FFRRGGBB`, or the input normalized when the tint is 0 or the colour unparseable.
 */
export function applyTint(argb: string, tint: number): string {
  const digits = argb.replace(/^#/, '');
  const match = /^(?:[0-9a-f]{2})?([0-9a-f]{6})$/i.exec(digits);
  if (match === null) return argb;
  const hex = match[1]!;
  if (!Number.isFinite(tint) || tint === 0) return `FF${hex.toUpperCase()}`;
  const red = parseInt(hex.slice(0, 2), 16) / 255;
  const green = parseInt(hex.slice(2, 4), 16) / 255;
  const blue = parseInt(hex.slice(4, 6), 16) / 255;
  const max = Math.max(red, green, blue);
  const min = Math.min(red, green, blue);
  let hue = 0;
  let saturation = 0;
  let light = (max + min) / 2;
  const delta = max - min;
  if (delta !== 0) {
    saturation = light > 0.5 ? delta / (2 - max - min) : delta / (max + min);
    if (max === red) hue = (green - blue) / delta + (green < blue ? 6 : 0);
    else if (max === green) hue = (blue - red) / delta + 2;
    else hue = (red - green) / delta + 4;
    hue /= 6;
  }
  light = tint < 0 ? light * (1 + tint) : light * (1 - tint) + tint;
  light = Math.min(1, Math.max(0, light));
  const channel = (offset: number): number => {
    let t = hue + offset;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    const q = light < 0.5 ? light * (1 + saturation) : light + saturation - light * saturation;
    const p = 2 * light - q;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const rgb =
    saturation === 0 ? [light, light, light] : [channel(1 / 3), channel(0), channel(-1 / 3)];
  return `FF${rgb
    .map((value) => Math.round(Math.min(1, Math.max(0, value)) * 255).toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase()}`;
}

/**
 * Resolves a theme reference to a colour value.
 *
 * @param reference Theme slot and tint.
 * @param palette The workbook's theme colours; Office's default when omitted.
 * @returns `FFRRGGBB`, or `undefined` for a slot outside 0–11.
 */
export function resolveThemeColor(
  reference: ThemeColorModel,
  palette: readonly string[] = DEFAULT_THEME_PALETTE,
): string | undefined {
  const base = palette[reference.theme] ?? DEFAULT_THEME_PALETTE[reference.theme];
  if (base === undefined) return undefined;
  return applyTint(base, reference.tint ?? 0);
}

/**
 * Resolves a theme reference against a workbook's own theme.
 *
 * @param workbook Workbook whose theme to use.
 * @param reference Theme slot and tint.
 * @returns `FFRRGGBB`, or `undefined` for a slot outside 0–11.
 */
export function resolveWorkbookThemeColor(
  workbook: Pick<WorkbookModel, 'themePalette'>,
  reference: ThemeColorModel,
): string | undefined {
  return resolveThemeColor(reference, workbook.themePalette ?? DEFAULT_THEME_PALETTE);
}

/**
 * Normalizes a theme reference, dropping a zero tint and clamping the rest.
 *
 * @param reference Reference to clean.
 * @returns A reference with `theme` an integer in 0–11, or `undefined` when it names no slot.
 */
export function normalizeThemeColor(reference: ThemeColorModel): ThemeColorModel | undefined {
  if (!Number.isInteger(reference.theme) || reference.theme < 0 || reference.theme > 11) return undefined;
  const tint = reference.tint;
  if (tint === undefined || !Number.isFinite(tint) || tint === 0) return { theme: reference.theme };
  return { theme: reference.theme, tint: Math.min(1, Math.max(-1, tint)) };
}

/**
 * Tells whether two theme references name the same colour.
 *
 * @param left First reference.
 * @param right Second reference.
 * @returns `true` when slot and tint agree.
 */
export function sameThemeColor(left: ThemeColorModel | undefined, right: ThemeColorModel | undefined): boolean {
  if (left === undefined || right === undefined) return left === right;
  return left.theme === right.theme && (left.tint ?? 0) === (right.tint ?? 0);
}
