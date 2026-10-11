/**
 * Row heights and column widths, and the rounding their unit conversion costs.
 *
 * Univer states both in whole pixels; the spreadsheet format states row heights in
 * points and column widths in characters. Going through the grid therefore rounds
 * a size to the nearest pixel, and coming back gives a value that is close to the
 * one that went in rather than equal to it. That drift is an accepted asymmetry,
 * but "accepted" is not a measurement: the quanta below are what comparing two
 * sizes "within the rounding" means, and `test/model-digest.test.ts` checks them
 * against the conversions in this file over a spread of sizes rather than trusting
 * the arithmetic in this comment.
 *
 * The conversions live here rather than in the adapter so that a comparison of two
 * documents does not have to pull Univer in to know what a pixel is worth.
 */

/** Points in an inch, which is how the format states a row height. */
const POINTS_PER_INCH = 72;

/** Pixels in an inch, which is Univer's own screen assumption. */
const SCREEN_DPI = 96;

/** Excel derives a column width in characters from a pixel width with this offset. */
const COLUMN_WIDTH_CHARACTER_PIXELS = 7;
const COLUMN_WIDTH_PADDING_PIXELS = 5;

/** Unit a size is stated in, so that the rounding it is compared within is known. */
export type SizeUnit = 'points' | 'characters';

/**
 * The most a row height can move by going through the grid.
 *
 * Half a pixel, in points: a size rounds to the nearest pixel, so it cannot be
 * further from the value that went in than half of one.
 */
export const SIZE_ROUNDING_POINTS = POINTS_PER_INCH / SCREEN_DPI / 2;

/**
 * The most a column width can move by going through the grid.
 *
 * Half a pixel, in characters, for the same reason.
 */
export const SIZE_ROUNDING_CHARACTERS = 1 / COLUMN_WIDTH_CHARACTER_PIXELS / 2;

/**
 * The rounding a unit is compared within.
 *
 * @param unit Unit of the size.
 * @returns The most it can move by going through the grid, in that unit.
 */
export function roundingFor(unit: SizeUnit): number {
  return unit === 'points' ? SIZE_ROUNDING_POINTS : SIZE_ROUNDING_CHARACTERS;
}

/**
 * Whether two sizes differ by no more than the rounding allows.
 *
 * The bound is exactly half a pixel, which is reached — not approached — when a
 * size lands halfway between two of them and the tie rounds up. The drift is
 * measured by subtracting two floating-point numbers, so an error of a few ulps
 * can put a tie a hair above the bound: `22.5` characters come back as
 * `22.571428571428573`, which is `0.07142857142857295` from where they started
 * against a bound of `0.07142857142857142`. The slack below is relative to the
 * sizes being compared, so it stays far under anything a reader could notice
 * while keeping arithmetic noise from being reported as a loss.
 *
 * @param left One size.
 * @param right The other.
 * @param unit Unit both are stated in.
 * @returns True when they differ by no more than the rounding allows.
 */
export function withinRounding(left: number, right: number, unit: SizeUnit): boolean {
  const drift = Math.abs(left - right);
  if (!Number.isFinite(drift)) return false;
  const slack = Number.EPSILON * Math.max(Math.abs(left), Math.abs(right), 1) * 4;
  return drift <= roundingFor(unit) + slack;
}

/**
 * Converts a column width in characters to Univer's pixel unit.
 *
 * @param characters Width in Excel character units.
 * @returns Width in pixels.
 */
export function charactersToPixels(characters: number): number {
  return Math.round(characters * COLUMN_WIDTH_CHARACTER_PIXELS + COLUMN_WIDTH_PADDING_PIXELS);
}

/**
 * Converts a pixel width back to Excel character units.
 *
 * @param pixels Width in pixels.
 * @returns Width in characters.
 */
export function pixelsToCharacters(pixels: number): number {
  return Math.max(0, (pixels - COLUMN_WIDTH_PADDING_PIXELS) / COLUMN_WIDTH_CHARACTER_PIXELS);
}

/**
 * Converts a row height in points to Univer's pixel unit.
 *
 * @param points Height in points.
 * @returns Height in pixels.
 */
export function pointsToPixels(points: number): number {
  return Math.round((points * SCREEN_DPI) / POINTS_PER_INCH);
}

/**
 * Converts a row height in pixels back to points.
 *
 * @param pixels Height in pixels.
 * @returns Height in points.
 */
export function pixelsToPoints(pixels: number): number {
  return (pixels * POINTS_PER_INCH) / SCREEN_DPI;
}
