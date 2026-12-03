/**
 * Style table interning.
 *
 * Excel stores one format record per distinct combination and lets cells refer
 * to it by index. Interning keeps memory and file size proportional to the
 * number of distinct formats instead of the number of formatted cells, and it
 * makes round-trip comparison of a `.xlsx` file meaningful: equal styles produce
 * equal records.
 */

import { normalizeThemeColor, resolveWorkbookThemeColor } from './theme-colors.js';
import type {
  BorderEdgeModel,
  CellStyleModel,
  FillModel,
  FontModel,
  GradientFillModel,
  StyleTableModel,
  ThemeColorModel,
  WorkbookModel,
} from './types.js';

/**
 * Creates a style table holding only the default record.
 *
 * Index 0 is always the default format, matching OOXML `cellXfs[0]`.
 *
 * @returns A fresh style table.
 */
export function createStyleTable(): StyleTableModel {
  return { cellXfs: [{}], preservedElements: new Map() };
}

/**
 * Builds the canonical key of a style record.
 *
 * Property order is fixed so that two equal styles always produce the same key,
 * whatever order their fields were assigned in.
 *
 * @param style Style record to key.
 * @returns A stable string key.
 */
export function styleKey(style: CellStyleModel): string {
  return JSON.stringify([
    style.font === undefined
      ? null
      : [
          style.font.name ?? null,
          style.font.size ?? null,
          style.font.bold ?? null,
          style.font.italic ?? null,
          style.font.underline ?? null,
          style.font.strike ?? null,
          style.font.color ?? null,
          style.font.underlineStyle ?? null,
          style.font.vertAlign ?? null,
          themeKey(style.font.colorTheme),
        ],
    style.fill === undefined
      ? null
      : [
          style.fill.pattern ?? null,
          style.fill.fgColor ?? null,
          style.fill.bgColor ?? null,
          themeKey(style.fill.fgTheme),
          themeKey(style.fill.bgTheme),
          gradientKey(style.fill.gradient),
        ],
    style.border === undefined
      ? null
      : [
          edgeKey(style.border.top),
          edgeKey(style.border.right),
          edgeKey(style.border.bottom),
          edgeKey(style.border.left),
          edgeKey(style.border.diagonal),
          style.border.diagonalUp ?? null,
          style.border.diagonalDown ?? null,
        ],
    style.alignment === undefined
      ? null
      : [
          style.alignment.horizontal ?? null,
          style.alignment.vertical ?? null,
          style.alignment.wrapText ?? null,
          style.alignment.textRotation ?? null,
          style.alignment.indent ?? null,
          style.alignment.shrinkToFit ?? null,
          style.alignment.readingOrder ?? null,
        ],
    style.numFmt ?? null,
    style.protection === undefined
      ? null
      : [style.protection.locked ?? null, style.protection.hidden ?? null],
  ]);
}

/**
 * Returns an interned index for a style, adding it when it is new.
 *
 * The record is copied before being stored, so later mutation of the caller's
 * object cannot invalidate an index that was already handed out.
 *
 * @param table Style table to intern into.
 * @param style Style to intern.
 * @returns The index of the style in `table.cellXfs`.
 */
export function internStyle(table: StyleTableModel, style: CellStyleModel): number {
  const key = styleKey(style);
  const existing = table.cellXfs.findIndex((candidate) => styleKey(candidate) === key);
  if (existing >= 0) return existing;
  const index = table.cellXfs.length;
  table.cellXfs.push(cloneStyle(style));
  return index;
}

/**
 * Reads a style record by index.
 *
 * @param table Style table to read.
 * @param index Index stored on a cell.
 * @returns The style, or `undefined` when the index is out of range.
 */
export function getStyleAt(table: StyleTableModel, index: number | undefined): CellStyleModel | undefined {
  if (index === undefined || index < 0 || index >= table.cellXfs.length) return undefined;
  return table.cellXfs[index];
}

/**
 * Resolves the effective style of a cell, falling back to the default record.
 *
 * @param workbook Workbook owning the style table.
 * @param styleIndex Index carried by the cell, if any.
 * @returns The style record, never `undefined`.
 */
export function resolveStyle(workbook: WorkbookModel, styleIndex: number | undefined): CellStyleModel {
  return getStyleAt(workbook.styles, styleIndex) ?? workbook.styles.cellXfs[0] ?? {};
}

/**
 * Copies a style record.
 *
 * @param style Style to copy.
 * @returns A structurally independent copy.
 */
export function cloneStyle(style: CellStyleModel): CellStyleModel {
  const copy: CellStyleModel = {};
  if (style.font !== undefined) copy.font = cloneFont(style.font);
  if (style.fill !== undefined) copy.fill = cloneFill(style.fill);
  if (style.border !== undefined) {
    const border: NonNullable<CellStyleModel['border']> = {};
    if (style.border.top !== undefined) border.top = cloneEdge(style.border.top);
    if (style.border.right !== undefined) border.right = cloneEdge(style.border.right);
    if (style.border.bottom !== undefined) border.bottom = cloneEdge(style.border.bottom);
    if (style.border.left !== undefined) border.left = cloneEdge(style.border.left);
    if (style.border.diagonal !== undefined) border.diagonal = cloneEdge(style.border.diagonal);
    if (style.border.diagonalUp !== undefined) border.diagonalUp = style.border.diagonalUp;
    if (style.border.diagonalDown !== undefined) border.diagonalDown = style.border.diagonalDown;
    copy.border = border;
  }
  if (style.alignment !== undefined) copy.alignment = { ...style.alignment };
  if (style.numFmt !== undefined) copy.numFmt = style.numFmt;
  if (style.protection !== undefined) copy.protection = { ...style.protection };
  return copy;
}

/**
 * Keys one border edge.
 *
 * @param edge Border edge, when present.
 * @returns A stable key fragment.
 */
function edgeKey(edge: BorderEdgeModel | undefined): string {
  return edge === undefined ? '-' : `${edge.style ?? ''}|${edge.color ?? ''}|${themeKey(edge.colorTheme)}`;
}

/**
 * Keys a theme reference.
 *
 * @param reference Reference, when present.
 * @returns A stable key fragment, `null` when absent.
 */
function themeKey(reference: ThemeColorModel | undefined): string | null {
  return reference === undefined ? null : `${reference.theme}/${reference.tint ?? 0}`;
}

/**
 * Canonicalizes a gradient so property order, implicit `linear` type, and zero
 * tints on stop themes produce identical keys.
 */
function gradientKey(gradient: GradientFillModel | undefined): unknown {
  if (gradient === undefined) return null;
  return [
    gradient.type ?? 'linear',
    gradient.degree ?? null,
    gradient.left ?? null,
    gradient.right ?? null,
    gradient.top ?? null,
    gradient.bottom ?? null,
    gradient.stops.map((stop) => [stop.position, stop.color ?? null, themeKey(stop.theme)]),
  ];
}

function cloneFont(font: FontModel): FontModel {
  const copy: FontModel = { ...font };
  if (font.colorTheme !== undefined) copy.colorTheme = { ...font.colorTheme };
  return copy;
}

function cloneGradient(gradient: GradientFillModel): GradientFillModel {
  return {
    ...gradient,
    stops: gradient.stops.map((stop) => ({
      ...stop,
      ...(stop.theme === undefined ? {} : { theme: { ...stop.theme } }),
    })),
  };
}

function cloneFill(fill: FillModel): FillModel {
  const copy: FillModel = { ...fill };
  if (fill.fgTheme !== undefined) copy.fgTheme = { ...fill.fgTheme };
  if (fill.bgTheme !== undefined) copy.bgTheme = { ...fill.bgTheme };
  if (fill.gradient !== undefined) copy.gradient = cloneGradient(fill.gradient);
  return copy;
}

function cloneEdge(edge: BorderEdgeModel): BorderEdgeModel {
  const copy: BorderEdgeModel = { ...edge };
  if (edge.colorTheme !== undefined) copy.colorTheme = { ...edge.colorTheme };
  return copy;
}

/**
 * Gives a font a theme colour, keeping the resolved value beside the reference.
 *
 * @param workbook Workbook whose theme resolves the colour.
 * @param font Font to edit; not mutated.
 * @param reference Theme slot and tint.
 * @returns A new font; unchanged when the slot is invalid.
 */
export function withFontThemeColor(workbook: WorkbookModel, font: FontModel, reference: ThemeColorModel): FontModel {
  const theme = normalizeThemeColor(reference);
  const color = theme === undefined ? undefined : resolveWorkbookThemeColor(workbook, theme);
  if (theme === undefined || color === undefined) return cloneFont(font);
  return { ...cloneFont(font), color, colorTheme: theme };
}

/**
 * Makes a flat fill of a theme colour.
 *
 * @param workbook Workbook whose theme resolves the colour.
 * @param reference Theme slot and tint.
 * @returns A solid fill carrying both the reference and its value; an empty fill when the slot is invalid.
 */
export function themeFill(workbook: WorkbookModel, reference: ThemeColorModel): FillModel {
  const theme = normalizeThemeColor(reference);
  const color = theme === undefined ? undefined : resolveWorkbookThemeColor(workbook, theme);
  if (theme === undefined || color === undefined) return {};
  return { pattern: 'solid', fgColor: color, fgTheme: theme };
}

/**
 * Builds a gradient fill.
 *
 * `fgColor` is set to the first stop so a view that cannot draw a gradient
 * shows a flat colour rather than nothing.
 *
 * @param workbook Workbook whose theme resolves theme stops.
 * @param gradient Gradient to use; stops are sorted, clamped to 0…1, and theme stops resolved.
 * @returns The fill, empty when the gradient has no usable stop.
 */
export function gradientFill(workbook: WorkbookModel, gradient: GradientFillModel): FillModel {
  const stops = gradient.stops
    .map((stop) => {
      if (!Number.isFinite(stop.position)) return undefined;
      const theme = stop.theme === undefined ? undefined : normalizeThemeColor(stop.theme);
      const color = theme === undefined ? stop.color : resolveWorkbookThemeColor(workbook, theme);
      if (color === undefined) return undefined;
      return {
        position: Math.min(1, Math.max(0, stop.position)),
        color,
        ...(theme === undefined ? {} : { theme }),
      };
    })
    .filter((stop): stop is NonNullable<typeof stop> => stop !== undefined)
    .sort((left, right) => left.position - right.position);
  if (stops.length === 0) return {};
  const { stops: _ignored, ...rest } = gradient;
  void _ignored;
  return { gradient: { ...rest, stops }, fgColor: stops[0]!.color };
}

/**
 * Merges a style patch onto a style the way an edit does.
 *
 * Properties of the patch win; the rest is kept. One rule beyond a plain merge:
 * a theme reference is only meaningful beside the colour it resolves to, so when
 * the patch sets a colour without the reference, the old reference is dropped —
 * recolouring a themed cell must not leave it pointing at the old slot.
 * The same holds for a gradient when the patch sets a flat foreground colour,
 * and for pattern fields when the patch sets a gradient.
 *
 * @param base Style to start from; not mutated.
 * @param patch Properties to set.
 * @returns A new style.
 */
export function patchStyle(base: CellStyleModel, patch: CellStyleModel): CellStyleModel {
  const result = cloneStyle(base);
  if (patch.font !== undefined) {
    const font = { ...(result.font ?? {}), ...cloneFont(patch.font) };
    if (patch.font.color !== undefined && patch.font.colorTheme === undefined) delete font.colorTheme;
    // A line style belongs to an underline: switching the underline off or to a
    // plain one must not leave a stale "double" behind.
    if ('underline' in patch.font && patch.font.underlineStyle === undefined) {
      delete font.underlineStyle;
    }
    result.font = font;
  }
  if (patch.fill !== undefined) {
    const fill = { ...(result.fill ?? {}), ...cloneFill(patch.fill) };
    if (patch.fill.fgColor !== undefined && patch.fill.fgTheme === undefined) delete fill.fgTheme;
    if (patch.fill.bgColor !== undefined && patch.fill.bgTheme === undefined) delete fill.bgTheme;
    if (patch.fill.gradient !== undefined) {
      delete fill.pattern;
      delete fill.bgColor;
      delete fill.bgTheme;
      if (patch.fill.fgTheme === undefined) delete fill.fgTheme;
    } else if (patch.fill.fgColor !== undefined || patch.fill.pattern !== undefined) {
      delete fill.gradient;
    }
    result.fill = fill;
  }
  if (patch.border !== undefined) {
    const border = { ...(result.border ?? {}) };
    for (const side of ['top', 'right', 'bottom', 'left', 'diagonal'] as const) {
      const edge = patch.border[side];
      if (edge === undefined) continue;
      const merged = { ...(border[side] ?? {}), ...cloneEdge(edge) };
      if (edge.color !== undefined && edge.colorTheme === undefined) delete merged.colorTheme;
      border[side] = merged;
    }
    if (patch.border.diagonalUp !== undefined) border.diagonalUp = patch.border.diagonalUp;
    if (patch.border.diagonalDown !== undefined) border.diagonalDown = patch.border.diagonalDown;
    result.border = border;
  }
  if (patch.alignment !== undefined) result.alignment = { ...(result.alignment ?? {}), ...patch.alignment };
  if (patch.numFmt !== undefined) result.numFmt = patch.numFmt;
  if (patch.protection !== undefined) result.protection = { ...(result.protection ?? {}), ...patch.protection };
  return result;
}
