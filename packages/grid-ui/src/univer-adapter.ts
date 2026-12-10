/**
 * Conversion between the CellForge document model and Univer's workbook snapshot.
 *
 * Ownership rule: the model is the source of truth for anything the grid does
 * not represent. Loading pushes the model into Univer; reading back takes the
 * cells, styles, merges, and layout from Univer and keeps the rest of the loaded
 * model untouched, so a field the grid never exposes cannot be erased by an edit.
 */

import {
  BaselineOffset,
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  DateSystem,
  HorizontalAlign,
  LocaleType,
  TextDecoration,
  VerticalAlign,
  WrapStrategy,
  type ICellData,
  type IBorderStyleData,
  type IRange,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
} from '@univerjs/core';
import {
  cloneChart,
  cloneConditionalFormat,
  cloneDataValidation,
  cloneDrawing,
  cloneExternalLink,
  clonePageSetup,
  clonePivot,
  cloneQuery,
  cloneRichTextRuns,
  cloneScript,
  cloneSheetProtection,
  cloneSlicer,
  cloneSparkline,
  cloneStyle,
  cloneThreadedComment,
  createStyleTable,
  forEachCellInRange,
  formatRangeA1,
  internStyle,
  isErrorValue,
  isValidSheetName,
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  normalizeRange,
  parseCellKey,
  parseRange,
  resolveStyle,
  toCellKey,
  type BordersModel,
  type CellModel,
  type CellStyleModel,
  type CellType,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import {
  charactersToPixels,
  pixelsToCharacters,
  pixelsToPoints,
  pointsToPixels,
} from './sizes.js';

/** Letter case of the palette both sides use. */
const HEX_COLOR_PATTERN = /^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/;

/** Zoom percentage the spreadsheet format calls the default. */
const DEFAULT_ZOOM_PERCENT = 100;

/** Style identifiers handed to Univer for interning-cell styles. */
function styleId(index: number): string {
  return `cf-${index}`;
}

/**
 * Converts an Excel colour to the `#RRGGBB` form Univer renders.
 *
 * @param color ARGB or RGB hex, with or without a leading `#`.
 * @returns The `#RRGGBB` form, or `undefined` when the value is not a colour.
 */
export function argbToHex(color: string | undefined): string | undefined {
  if (color === undefined) return undefined;
  const match = HEX_COLOR_PATTERN.exec(color);
  if (match === null) return undefined;
  const digits = match[1]!;
  return `#${digits.length === 8 ? digits.slice(2) : digits}`.toUpperCase();
}

/**
 * Converts a `#RRGGBB` or `#AARRGGBB` colour to the ARGB form Excel stores.
 *
 * @param color Hex colour, with or without a leading `#`.
 * @returns The eight-digit ARGB value, or `undefined` when unparseable.
 */
export function hexToArgb(color: string | undefined): string | undefined {
  if (color === undefined) return undefined;
  const match = HEX_COLOR_PATTERN.exec(color);
  if (match === null) return undefined;
  const digits = match[1]!;
  return (digits.length === 8 ? digits : `FF${digits}`).toUpperCase();
}

/** OOXML camelCase border style names mapped to Univer's enum. */
const BORDER_STYLE_TO_UNIVER: Readonly<Record<string, BorderStyleTypes>> = {
  none: BorderStyleTypes.NONE,
  thin: BorderStyleTypes.THIN,
  hair: BorderStyleTypes.HAIR,
  dotted: BorderStyleTypes.DOTTED,
  dashed: BorderStyleTypes.DASHED,
  dashDot: BorderStyleTypes.DASH_DOT,
  dashDotDot: BorderStyleTypes.DASH_DOT_DOT,
  double: BorderStyleTypes.DOUBLE,
  medium: BorderStyleTypes.MEDIUM,
  mediumDashed: BorderStyleTypes.MEDIUM_DASHED,
  mediumDashDot: BorderStyleTypes.MEDIUM_DASH_DOT,
  mediumDashDotDot: BorderStyleTypes.MEDIUM_DASH_DOT_DOT,
  slantDashDot: BorderStyleTypes.SLANT_DASH_DOT,
  thick: BorderStyleTypes.THICK,
};

/** Univer border style enum values mapped back to OOXML camelCase names. */
const UNIVER_TO_BORDER_STYLE: Readonly<Record<number, string>> = {
  [BorderStyleTypes.THIN]: 'thin',
  [BorderStyleTypes.HAIR]: 'hair',
  [BorderStyleTypes.DOTTED]: 'dotted',
  [BorderStyleTypes.DASHED]: 'dashed',
  [BorderStyleTypes.DASH_DOT]: 'dashDot',
  [BorderStyleTypes.DASH_DOT_DOT]: 'dashDotDot',
  [BorderStyleTypes.DOUBLE]: 'double',
  [BorderStyleTypes.MEDIUM]: 'medium',
  [BorderStyleTypes.MEDIUM_DASHED]: 'mediumDashed',
  [BorderStyleTypes.MEDIUM_DASH_DOT]: 'mediumDashDot',
  [BorderStyleTypes.MEDIUM_DASH_DOT_DOT]: 'mediumDashDotDot',
  [BorderStyleTypes.SLANT_DASH_DOT]: 'slantDashDot',
  [BorderStyleTypes.THICK]: 'thick',
};

/**
 * Converts one border edge to Univer's border descriptor.
 *
 * @param edge Border edge from the model.
 * @returns The Univer descriptor, or `undefined` when the edge has no style.
 */
function toUniverBorderEdge(
  edge: { style?: string; color?: string } | undefined,
): { s: BorderStyleTypes; cl: { rgb: string } } | undefined {
  if (edge?.style === undefined || edge.style === 'none') return undefined;
  const style = BORDER_STYLE_TO_UNIVER[edge.style] ?? BorderStyleTypes.THIN;
  return {
    s: style,
    cl: { rgb: argbToHex(edge.color) ?? '#000000' },
  };
}

/**
 * Converts a model style into the Univer style record.
 *
 * @param style Model style.
 * @returns The Univer style, or `undefined` when the style carries nothing.
 */
export function toUniverStyle(style: CellStyleModel): IStyleData | undefined {
  const converted: IStyleData = {};

  if (style.font !== undefined) {
    if (style.font.name !== undefined) converted.ff = style.font.name;
    if (style.font.size !== undefined) converted.fs = style.font.size;
    if (style.font.bold !== undefined) converted.bl = style.font.bold ? BooleanNumber.TRUE : BooleanNumber.FALSE;
    if (style.font.italic !== undefined) converted.it = style.font.italic ? BooleanNumber.TRUE : BooleanNumber.FALSE;
    if (style.font.underline === true) {
      // Univer draws a single and a double line; the accounting variants show as
      // the plain line of the same count, and the model keeps the exact style.
      const double = style.font.underlineStyle === 'double' || style.font.underlineStyle === 'doubleAccounting';
      converted.ul = double ? { s: BooleanNumber.TRUE, t: TextDecoration.DOUBLE } : { s: BooleanNumber.TRUE };
    }
    if (style.font.vertAlign === 'superscript') converted.va = BaselineOffset.SUPERSCRIPT;
    else if (style.font.vertAlign === 'subscript') converted.va = BaselineOffset.SUBSCRIPT;
    if (style.font.strike === true) converted.st = { s: BooleanNumber.TRUE };
    const color = argbToHex(style.font.color);
    if (color !== undefined) converted.cl = { rgb: color };
  }

  if (style.fill !== undefined) {
    const background = argbToHex(style.fill.fgColor ?? style.fill.bgColor);
    if (background !== undefined) converted.bg = { rgb: background };
  }

  if (style.border !== undefined) {
    const border: NonNullable<IStyleData['bd']> = {};
    const top = toUniverBorderEdge(style.border.top);
    const right = toUniverBorderEdge(style.border.right);
    const bottom = toUniverBorderEdge(style.border.bottom);
    const left = toUniverBorderEdge(style.border.left);
    if (top !== undefined) border.t = top;
    if (right !== undefined) border.r = right;
    if (bottom !== undefined) border.b = bottom;
    if (left !== undefined) border.l = left;
    // A diagonal runs one way or the other, which is what the two flags say and
    // what Univer's two diagonal edges name: top-left to bottom-right is Excel's
    // `diagonalDown`, bottom-left to top-right is its `diagonalUp`.
    if (style.border.diagonalDown === true) {
      const edge = toUniverBorderEdge(style.border.diagonal);
      if (edge !== undefined) border.tl_br = edge;
    }
    if (style.border.diagonalUp === true) {
      const edge = toUniverBorderEdge(style.border.diagonal);
      if (edge !== undefined) border.bl_tr = edge;
    }
    if (Object.keys(border).length > 0) converted.bd = border;
  }

  if (style.alignment !== undefined) {
    const horizontal = alignmentToUniver(style.alignment.horizontal);
    if (horizontal !== undefined) converted.ht = horizontal;
    const vertical = verticalToUniver(style.alignment.vertical);
    if (vertical !== undefined) converted.vt = vertical;
    if (style.alignment.wrapText === true) converted.tb = WrapStrategy.WRAP;
    if (style.alignment.shrinkToFit === true) converted.stf = BooleanNumber.TRUE;
    // Rotations the two sides agree on: the counter-clockwise quarter turn, and
    // the stacked text Excel calls 255. What Excel encodes between 90 and 180 —
    // the same quarter turn the other way — is left to the model, which keeps it
    // rather than having this conversion guess an encoding.
    if (style.alignment.textRotation === 255) converted.tr = { a: 0, v: BooleanNumber.TRUE };
    else if (
      style.alignment.textRotation !== undefined &&
      style.alignment.textRotation > 0 &&
      style.alignment.textRotation <= 90
    ) {
      converted.tr = { a: style.alignment.textRotation };
    }
  }

  if (style.numFmt !== undefined && style.numFmt !== '') converted.n = { pattern: style.numFmt };

  return Object.keys(converted).length === 0 ? undefined : converted;
}

/**
 * Converts a Univer style record back into the model style.
 *
 * @param style Univer style, an interned style id, or a null value.
 * @param styles Style table the snapshot carries, used to resolve ids.
 * @returns The model style, or `undefined` when nothing is set.
 */
export function fromUniverStyle(
  style: IStyleData | string | null | undefined | void,
  styles: IWorkbookData['styles'],
): CellStyleModel | undefined {
  const resolved = typeof style === 'string' ? (styles[style] ?? undefined) : (style ?? undefined);
  if (resolved === null || resolved === undefined) return undefined;

  const model: CellStyleModel = {};
  const font: NonNullable<CellStyleModel['font']> = {};
  if (resolved.ff != null) font.name = resolved.ff;
  if (resolved.fs != null) font.size = resolved.fs;
  if (resolved.bl != null) font.bold = resolved.bl === BooleanNumber.TRUE;
  if (resolved.it != null) font.italic = resolved.it === BooleanNumber.TRUE;
  if (resolved.ul?.s === BooleanNumber.TRUE) {
    font.underline = true;
    if (resolved.ul.t === TextDecoration.DOUBLE) font.underlineStyle = 'double';
  }
  if (resolved.va === BaselineOffset.SUPERSCRIPT) font.vertAlign = 'superscript';
  else if (resolved.va === BaselineOffset.SUBSCRIPT) font.vertAlign = 'subscript';
  if (resolved.st?.s === BooleanNumber.TRUE) font.strike = true;
  if (resolved.cl?.rgb != null) font.color = hexToArgb(resolved.cl.rgb);
  if (Object.keys(font).length > 0) model.font = font;

  if (resolved.bg?.rgb != null) model.fill = { pattern: 'solid', fgColor: hexToArgb(resolved.bg.rgb) };

  if (resolved.bd != null) {
    const border: BordersModel = {};
    const top = fromUniverBorderEdge(resolved.bd.t);
    const right = fromUniverBorderEdge(resolved.bd.r);
    const bottom = fromUniverBorderEdge(resolved.bd.b);
    const left = fromUniverBorderEdge(resolved.bd.l);
    if (top !== undefined) border.top = top;
    if (right !== undefined) border.right = right;
    if (bottom !== undefined) border.bottom = bottom;
    if (left !== undefined) border.left = left;
    // The edge the user drew, and the direction it runs in: Univer keeps the
    // direction in the name of the edge, Excel in a flag beside the edge.
    const down = fromUniverBorderEdge(resolved.bd.tl_br);
    const up = fromUniverBorderEdge(resolved.bd.bl_tr);
    if (down !== undefined) {
      border.diagonal = down;
      border.diagonalDown = true;
    }
    if (up !== undefined) {
      border.diagonal = up;
      border.diagonalUp = true;
    }
    if (Object.keys(border).length > 0) model.border = border;
  }

  const alignment: NonNullable<CellStyleModel['alignment']> = {};
  if (resolved.ht != null) {
    const horizontal = univerToAlignment(resolved.ht);
    if (horizontal !== undefined) alignment.horizontal = horizontal;
  }
  if (resolved.vt != null) {
    const vertical = univerToVertical(resolved.vt);
    if (vertical !== undefined) alignment.vertical = vertical;
  }
  if (resolved.tb === WrapStrategy.WRAP) alignment.wrapText = true;
  if (resolved.stf === BooleanNumber.TRUE) alignment.shrinkToFit = true;
  if (resolved.tr != null) {
    if (resolved.tr.v === BooleanNumber.TRUE) {
      alignment.textRotation = 255;
    } else if (resolved.tr.a !== undefined) {
      if (resolved.tr.a < 0) {
        // Univer encodes clockwise rotations as negative angles (-1..-90);
        // OOXML encodes the same quarter turn as 91..180.
        alignment.textRotation = Math.min(180, 90 + Math.abs(Math.round(resolved.tr.a)));
      } else if (resolved.tr.a > 0) {
        alignment.textRotation = Math.min(90, Math.round(resolved.tr.a));
      } else {
        alignment.textRotation = 0;
      }
    }
  }
  if (Object.keys(alignment).length > 0) model.alignment = alignment;

  if (resolved.n?.pattern != null) model.numFmt = resolved.n.pattern;

  return Object.keys(model).length === 0 ? undefined : model;
}

/**
 * Converts a Univer border edge to the model form.
 *
 * @param edge Univer border edge.
 * @returns The model edge, or `undefined` when absent.
 */
function fromUniverBorderEdge(edge: IBorderStyleData | null | undefined | void): { style?: string; color?: string } | undefined {
  if (edge?.s == null || edge.s === BorderStyleTypes.NONE) return undefined;
  const style = UNIVER_TO_BORDER_STYLE[edge.s] ?? 'thin';
  return { style, color: hexToArgb(edge.cl?.rgb ?? undefined) };
}

/**
 * Maps a model horizontal alignment value to the Univer enum.
 *
 * @param value Model value.
 * @returns The Univer alignment, or `undefined` when the model value is unknown.
 */
function alignmentToUniver(value: string | undefined): HorizontalAlign | undefined {
  switch (value) {
    case 'left':
      return HorizontalAlign.LEFT;
    case 'center':
      return HorizontalAlign.CENTER;
    case 'right':
      return HorizontalAlign.RIGHT;
    default:
      return undefined;
  }
}

/**
 * Maps a model vertical alignment value to the Univer enum.
 *
 * @param value Model value.
 * @returns The Univer alignment, or `undefined` when the model value is unknown.
 */
function verticalToUniver(value: string | undefined): VerticalAlign | undefined {
  switch (value) {
    case 'top':
      return VerticalAlign.TOP;
    case 'middle':
      return VerticalAlign.MIDDLE;
    case 'bottom':
      return VerticalAlign.BOTTOM;
    default:
      return undefined;
  }
}

/**
 * Maps a Univer horizontal alignment back to its model value.
 *
 * @param value Univer alignment.
 * @returns The model value, or `undefined` when it has no model equivalent.
 */
function univerToAlignment(value: HorizontalAlign): string | undefined {
  switch (value) {
    case HorizontalAlign.LEFT:
      return 'left';
    case HorizontalAlign.CENTER:
      return 'center';
    case HorizontalAlign.RIGHT:
      return 'right';
    default:
      return undefined;
  }
}

/**
 * Maps a Univer vertical alignment back to its model value.
 *
 * @param value Univer alignment.
 * @returns The model value, or `undefined` when it has no model equivalent.
 */
function univerToVertical(value: VerticalAlign): string | undefined {
  switch (value) {
    case VerticalAlign.TOP:
      return 'top';
    case VerticalAlign.MIDDLE:
      return 'middle';
    case VerticalAlign.BOTTOM:
      return 'bottom';
    default:
      return undefined;
  }
}

/**
 * Converts a model range to a Univer range.
 *
 * @param range Model range.
 * @returns The Univer range.
 */
export function toUniverRange(range: { start: { row: number; col: number }; end: { row: number; col: number } }): IRange {
  return {
    startRow: range.start.row,
    startColumn: range.start.col,
    endRow: range.end.row,
    endColumn: range.end.col,
  };
}

/**
 * Converts a Univer range to a model range.
 *
 * @param range Univer range.
 * @returns The model range.
 */
export function fromUniverRange(range: IRange): { start: { row: number; col: number }; end: { row: number; col: number } } {
  return {
    start: { row: range.startRow, col: range.startColumn },
    end: { row: range.endRow, col: range.endColumn },
  };
}

/**
 * Converts one model cell to the Univer cell record.
 *
 * Errors become strings: the grid has no error cell type, and the model remains
 * authoritative for them, so the round trip is repaired by `fromUniverWorkbook`.
 *
 * @param cell Model cell.
 * @param styles Style table being built, so a cell-level number format can be
 *   interned as its own record.
 * @returns The Univer cell.
 */
function toUniverCell(cell: CellModel, styles: Record<string, IStyleData>): ICellData {
  const data: ICellData = {};
  const baseStyle = cell.s === undefined ? undefined : styles[styleId(cell.s)];

  if (cell.v !== undefined) data.v = cell.v;
  switch (cell.t) {
    case 'n':
    case 'd':
      data.t = CellValueType.NUMBER;
      break;
    case 's':
    case 'e':
      data.t = CellValueType.STRING;
      break;
    case 'b':
      data.t = CellValueType.BOOLEAN;
      break;
    case 'z':
      break;
    default:
      break;
  }

  if (cell.f !== undefined) data.f = `=${cell.f}`;
  if (cell.F !== undefined) data.ref = cell.F;
  if (cell.D === true) data.fd = BooleanNumber.TRUE;

  if (cell.z !== undefined && cell.z !== '') {
    // A cell-level format wins over the record it refers to, so it is materialized
    // as its own style that Univer can render.
    data.s = { ...(baseStyle ?? {}), n: { pattern: cell.z } };
  } else if (baseStyle !== undefined) {
    data.s = baseStyle;
  } else if (cell.s !== undefined) {
    data.s = styleId(cell.s);
  }

  return data;
}

/**
 * Converts a worksheet to the Univer snapshot form.
 *
 * @param sheet Model worksheet.
 * @param styles Style table being built.
 * @returns The Univer worksheet.
 */
function toUniverSheet(sheet: SheetModel, styles: Record<string, IStyleData>): Partial<IWorksheetData> {
  const cellData: Record<number, Record<number, ICellData>> = {};
  let usedRows = 0;
  let usedColumns = 0;
  for (const [key, cell] of sheet.cells) {
    const ref = parseCellKey(key);
    if (ref === undefined) continue;
    const row = (cellData[ref.row] ??= {});
    row[ref.col] = toUniverCell(cell, styles);
    usedRows = Math.max(usedRows, ref.row);
    usedColumns = Math.max(usedColumns, ref.col);
  }

  for (const row of Object.keys(cellData)) usedRows = Math.max(usedRows, Number(row));
  for (const merge of sheet.merges) {
    usedRows = Math.max(usedRows, merge.end.row);
    usedColumns = Math.max(usedColumns, merge.end.col);
  }

  const rowData: Record<number, { h?: number; hd?: BooleanNumber }> = {};
  for (const [index, height] of sheet.rowHeights) {
    rowData[index] = { h: pointsToPixels(height) };
    usedRows = Math.max(usedRows, index);
  }
  for (const index of sheet.hiddenRows) {
    rowData[index] = { ...(rowData[index] ?? {}), hd: BooleanNumber.TRUE };
    usedRows = Math.max(usedRows, index);
  }

  const columnData: Record<number, { w?: number; hd?: BooleanNumber }> = {};
  for (const [index, width] of sheet.colWidths) {
    columnData[index] = { w: charactersToPixels(width) };
    usedColumns = Math.max(usedColumns, index);
  }
  for (const index of sheet.hiddenCols) {
    columnData[index] = { ...(columnData[index] ?? {}), hd: BooleanNumber.TRUE };
    usedColumns = Math.max(usedColumns, index);
  }

  const worksheet: Partial<IWorksheetData> = {
    id: sheet.id,
    name: sheet.name,
    tabColor: argbToHex(sheet.tabColor) ?? '',
    hidden: sheet.visibility === 'visible' ? 0 : sheet.visibility === 'hidden' ? 1 : 2,
    freeze: {
      xSplit: sheet.panes.frozenCols,
      ySplit: sheet.panes.frozenRows,
      startRow: sheet.panes.frozenRows,
      startColumn: sheet.panes.frozenCols,
    },
    rowCount: Math.min(MAX_ROW_INDEX + 1, Math.max(1000, usedRows + 200)),
    columnCount: Math.min(MAX_COLUMN_INDEX + 1, Math.max(50, usedColumns + 20)),
    defaultColumnWidth: charactersToPixels(sheet.defaultColWidth),
    defaultRowHeight: pointsToPixels(sheet.defaultRowHeight),
    mergeData: sheet.merges.map(toUniverRange),
    cellData,
    rowData,
    columnData,
    showGridlines: sheet.showGridLines === false ? BooleanNumber.FALSE : BooleanNumber.TRUE,
    rightToLeft: sheet.rightToLeft === true ? BooleanNumber.TRUE : BooleanNumber.FALSE,
    zoomRatio: (sheet.zoomScale ?? DEFAULT_ZOOM_PERCENT) / 100,
    scrollTop: 0,
    scrollLeft: 0,
    rowHeader: { width: 46 },
    columnHeader: { height: 20 },
  };
  return worksheet;
}

/**
 * Builds the Univer workbook snapshot for a model.
 *
 * @param model Workbook to render.
 * @param options Locale and application version stamped on the document.
 * @returns A snapshot ready for `univerAPI.createWorkbook`.
 */
export function toUniverWorkbook(
  model: WorkbookModel,
  options: { locale: LocaleType; appVersion: string },
): Partial<IWorkbookData> {
  const styles: Record<string, IStyleData> = {};
  model.styles.cellXfs.forEach((style, index) => {
    const converted = toUniverStyle(style);
    if (converted !== undefined) styles[styleId(index)] = converted;
  });

  const sheets: Record<string, Partial<IWorksheetData>> = {};
  for (const sheet of model.sheets) sheets[sheet.id] = toUniverSheet(sheet, styles);

  return {
    id: model.id,
    name: 'CellForge',
    appVersion: options.appVersion,
    locale: options.locale,
    dateSystem: model.dateSystem === '1904' ? DateSystem.Date1904 : DateSystem.Date1900,
    styles,
    sheetOrder: model.sheets.map((sheet) => sheet.id),
    sheets,
  };
}

/**
 * Settings no grid shown by this application has a control for.
 *
 * Listed in one place rather than read one by one, so that adding a setting to
 * the model and forgetting it here is a visible omission rather than a silent
 * loss: the file harness compares the model it built with the model that came
 * back, and this is where a missing name would show up as a difference.
 */
function copyUnshown(source: SheetModel | undefined, target: SheetModel): void {
  if (source === undefined) return;
  const carried = {
    showZeros: source.showZeros,
    showFormulas: source.showFormulas,
    showRowColHeaders: source.showRowColHeaders,
    viewMode: source.viewMode,
    zoomScaleNormal: source.zoomScaleNormal,
    zeroHeight: source.zeroHeight,
    baseColWidth: source.baseColWidth,
    customHeight: source.customHeight,
    thickTop: source.thickTop,
    thickBottom: source.thickBottom,
  };
  for (const [key, value] of Object.entries(carried)) {
    if (value !== undefined) Object.assign(target, { [key]: value });
  }
  // Copied rather than shared: two models pointing at one map would mean a grid
  // edit reaching back into the document it was loaded from.
  if (source.preservedViewAttributes !== undefined) {
    target.preservedViewAttributes = new Map(source.preservedViewAttributes);
  }
  if (source.selections !== undefined) {
    target.selections = source.selections.map((selection) => ({ ...selection }));
  }
  // How the sheet prints is not drawn by the grid either.
  if (source.pageSetup !== undefined) target.pageSetup = clonePageSetup(source.pageSetup);
  // A split view is not a frozen pane — it is a divider the user dragged — and no
  // grid shown by this application draws one. It is kept rather than dropped.
  if (source.splitPanes !== undefined) target.splitPanes = { ...source.splitPanes };
  // Charts are drawn by the shell overlay, not by Univer's snapshot: they must
  // survive a grid round trip the same way a preserved drawing relationship does.
  if (source.charts !== undefined) {
    target.charts = source.charts.map((chart) => cloneChart(chart));
  }
  // Pivot tables are not drawn by Univer's snapshot; they must survive a grid
  // round trip the same way charts and preserved relationships do.
  if (source.pivots !== undefined) {
    target.pivots = source.pivots.map((pivot) => clonePivot(pivot));
  }
  // Structured tables are metadata over cells Univer already holds: the grid
  // does not know them, so the model's own copy has to come back.
  if (source.tables !== undefined) {
    target.tables = source.tables.map((table) => ({
      ...table,
      columns: table.columns.map((column) => ({ ...column })),
    }));
  }
  // Notes are drawn by the shell, not by Univer's snapshot, and they are anchored
  // to a cell address rather than to a cell object: the model's copy is the truth.
  if (source.comments !== undefined) target.comments = source.comments.map((comment) => ({ ...comment }));
  // Pictures and shapes are floating objects the grid does not draw yet; the
  // picture bytes are shared, never copied (they are not edited in place).
  if (source.drawings !== undefined) target.drawings = source.drawings.map((drawing) => cloneDrawing(drawing));
  // Conditional formatting and data validation rules are evaluated by the shell overlay.
  if (source.conditionalFormats !== undefined) {
    target.conditionalFormats = source.conditionalFormats.map((rule) => cloneConditionalFormat(rule));
  }
  if (source.dataValidations !== undefined) {
    target.dataValidations = source.dataValidations.map((rule) => cloneDataValidation(rule));
  }
  if (source.sparklines !== undefined) {
    target.sparklines = source.sparklines.map((sparkline) => cloneSparkline(sparkline));
  }
  if (source.protection !== undefined) {
    target.protection = cloneSheetProtection(source.protection);
  }
  if (source.threadedComments !== undefined) {
    target.threadedComments = source.threadedComments.map((tc) => cloneThreadedComment(tc));
  }
  if (source.slicers !== undefined) {
    target.slicers = source.slicers.map((slicer) => cloneSlicer(slicer));
  }
}

/**
 * Gives a style the grid rebuilt back what the grid cannot show.
 *
 * Univer states a colour as a value, a fill as one flat colour and an underline
 * as single or double, so a style it hands back has lost the theme reference, the
 * gradient, the pattern and the accounting line the model held. They are not the
 * user's to lose: each is restored when the property the grid *can* show — the
 * colour, the underline — is the one it was given. Recolouring a cell is a real
 * change and drops the reference with it, which is what an edit means.
 *
 * @param shown Style rebuilt from the grid.
 * @param previousCell Same cell in the model the grid was handed, if any.
 * @param previousModel That model.
 * @returns The style to record, `shown` itself when there is nothing to restore.
 */
function carryUnshown(
  shown: CellStyleModel | undefined,
  previousCell: CellModel | undefined,
  previousModel: WorkbookModel | undefined,
): CellStyleModel | undefined {
  if (shown === undefined || previousCell === undefined || previousModel === undefined) return shown;
  const before = resolveStyle(previousModel, previousCell.s);
  const result = cloneStyle(shown);
  const sameColor = (left: string | undefined, right: string | undefined): boolean =>
    left !== undefined && right !== undefined && hexToArgb(left) === hexToArgb(right);

  if (result.font !== undefined && before.font !== undefined) {
    if (before.font.colorTheme !== undefined && sameColor(result.font.color, before.font.color)) {
      result.font.colorTheme = { ...before.font.colorTheme };
    }
    const visible = (line: string | undefined): 'single' | 'double' =>
      line === 'double' || line === 'doubleAccounting' ? 'double' : 'single';
    if (
      result.font.underline === true &&
      before.font.underline === true &&
      before.font.underlineStyle !== undefined &&
      visible(before.font.underlineStyle) === visible(result.font.underlineStyle)
    ) {
      result.font.underlineStyle = before.font.underlineStyle;
    }
  }

  if (result.fill !== undefined && before.fill !== undefined) {
    // A gradient and a pattern are drawn flat by the grid, in `fgColor ?? bgColor`.
    const shownColor = result.fill.fgColor;
    const keptColor = before.fill.fgColor ?? before.fill.bgColor;
    if (sameColor(shownColor, keptColor)) {
      if (
        before.fill.gradient !== undefined ||
        (before.fill.pattern !== undefined && before.fill.pattern !== 'solid')
      ) {
        result.fill = cloneStyle({ fill: before.fill }).fill!;
      } else {
        if (before.fill.fgTheme !== undefined && sameColor(shownColor, before.fill.fgColor)) {
          result.fill.fgTheme = { ...before.fill.fgTheme };
        }
        if (before.fill.bgColor !== undefined) {
          result.fill.bgColor = before.fill.bgColor;
        }
        if (before.fill.bgTheme !== undefined) {
          result.fill.bgTheme = { ...before.fill.bgTheme };
        }
      }
    }
  }

  if (result.border !== undefined && before.border !== undefined) {
    for (const side of ['top', 'right', 'bottom', 'left', 'diagonal'] as const) {
      const edge = result.border[side];
      const was = before.border[side];
      if (
        edge !== undefined &&
        was?.colorTheme !== undefined &&
        edge.style === was.style &&
        sameColor(edge.color, was.color)
      ) {
        edge.colorTheme = { ...was.colorTheme };
      }
    }
  }

  if (before.alignment !== undefined) {
    const alignment = result.alignment !== undefined ? { ...result.alignment } : {};
    if (before.alignment.indent !== undefined && alignment.indent === undefined) {
      alignment.indent = before.alignment.indent;
    }
    if (before.alignment.readingOrder !== undefined && alignment.readingOrder === undefined) {
      alignment.readingOrder = before.alignment.readingOrder;
    }
    if (
      before.alignment.textRotation !== undefined &&
      before.alignment.textRotation > 90 &&
      before.alignment.textRotation <= 180 &&
      alignment.textRotation === undefined
    ) {
      alignment.textRotation = before.alignment.textRotation;
    }
    if (
      before.alignment.horizontal !== undefined &&
      alignmentToUniver(before.alignment.horizontal) === undefined &&
      alignment.horizontal === undefined
    ) {
      alignment.horizontal = before.alignment.horizontal;
    }
    if (
      before.alignment.vertical !== undefined &&
      verticalToUniver(before.alignment.vertical) === undefined &&
      alignment.vertical === undefined
    ) {
      alignment.vertical = before.alignment.vertical;
    }
    if (Object.keys(alignment).length > 0) result.alignment = alignment;
  }

  if (before.protection !== undefined && result.protection === undefined) {
    result.protection = { ...before.protection };
  }

  return result;
}

/**
 * Reconstructs the Univer style record `toUniverCell` originally handed to the
 * grid for `previousCell`, including any cell-level number format `z`.
 */
function expectedUniverStyle(
  previousModel: WorkbookModel,
  previousCell: CellModel,
): IStyleData | undefined {
  const base = toUniverStyle(resolveStyle(previousModel, previousCell.s));
  if (previousCell.z !== undefined && previousCell.z !== '') {
    return { ...(base ?? {}), n: { pattern: previousCell.z } };
  }
  return base;
}

/**
 * Reports whether the grid hands back the style the model states.
 *
 * By content, and only when the two objects are not the same one: Univer rebuilds
 * a style it was given when anything about the cell moved, so the reference
 * comparison above answers the ordinary case and this answers the rest.
 *
 * @param previousModel Model the grid was handed.
 * @param previousCell Cell in that model.
 * @param gridStyle Style the snapshot states now.
 * @returns `true` when nothing about the formatting changed.
 */
function unmovedByContent(
  previousModel: WorkbookModel | undefined,
  previousCell: CellModel,
  gridStyle: IStyleData | undefined,
): boolean {
  if (previousModel === undefined) return false;
  return univerStyleKey(expectedUniverStyle(previousModel, previousCell)) === univerStyleKey(gridStyle);
}

/**
 * Reads the style a snapshot cell states, as Univer describes one.
 *
 * @param cell Cell of a snapshot.
 * @param styles Style table of that snapshot.
 * @returns The style record, or `undefined` when the cell states none.
 */
function univerStyleFrom(cell: ICellData, styles: IWorkbookData['styles']): IStyleData | undefined {
  const style = cell.s;
  if (style === null || style === undefined) return undefined;
  return typeof style === 'string' ? (styles[style] ?? undefined) : style;
}

/**
 * Reads one view setting back out of the grid.
 *
 * The snapshot always states these fields, so their value alone cannot say
 * whether the document ever mentioned them: `true` for the gridlines means
 * either that the file said so or that nobody said anything. What separates the
 * two is the model the grid was handed — a setting that did not move stays as it
 * was stated, and one that moved is the user's doing and is recorded. The same
 * rule as for the outline levels: a view that cannot express a property must not
 * be able to erase it.
 *
 * @param sent Value the grid was given, the format default when nothing was stated.
 * @param shown Value the grid reports now.
 * @param stated What the previous model stated, `undefined` when it stated nothing.
 * @returns What the model should state now, `undefined` for "nothing".
 */
function viewSetting<T>(sent: T, shown: T, stated: T | undefined): T | undefined {
  return shown === sent ? stated : shown;
}

/**
 * The part of a Univer worksheet that knows which cells a formula spilled into.
 *
 * A snapshot does not: Univer keeps the result of a dynamic array in its formula
 * data and marks the cells it fills when they are read one by one. The grid hands
 * the adapter the worksheet itself, through this narrow view of it.
 */
export interface SpillSource {
  /** The cell as the grid shows it, spilled values included. */
  getCell(row: number, col: number): (ICellData & { isInArrayFormulaRange?: boolean | null | void }) | null | undefined | void;
}

/**
 * Records, in the model, what the grid's dynamic array formulas spilled.
 *
 * Without this, a formula typed in the grid — `=SEQUENCE(3)`, `=SORT(A1:A9)` —
 * comes back as an ordinary formula with its first value: no `D`, no spill range,
 * and none of the cells it filled. The file written from that is wrong in the way
 * that matters most: Excel opens an unmarked formula with implicit intersection
 * and shows one cell.
 *
 * The anchor of a spill is a cell with a formula the grid flags as filling an
 * array; its extent is the run of flagged cells below and to the right of it,
 * stopping at the next formula, since a spill never covers another one. The
 * anchor is marked `D` with the spill range in `F`, and each spilled cell holds
 * its value, as Excel stores them. A cell the model held from an earlier spill, which the
 * grid no longer covers and nobody changed, is removed instead of left behind
 * as a constant.
 *
 * @param sheet Worksheet rebuilt from the snapshot, updated in place.
 * @param source The grid's worksheet.
 * @param previousSheet Same worksheet in the model the grid was handed.
 */
function applySpills(sheet: SheetModel, source: SpillSource, previousSheet: SheetModel | undefined): void {
  const flagged = (row: number, col: number): boolean => source.getCell(row, col)?.isInArrayFormulaRange === true;
  const covered = new Set<string>();

  // Process anchors in reading order (top-to-bottom, left-to-right) so an
  // earlier spill above/right (e.g. B1:B3) claims its cells before a staggered
  // neighbour (e.g. A2) expands horizontally into them.
  const anchors: { key: string; cell: CellModel; at: { row: number; col: number } }[] = [];
  for (const [key, cell] of sheet.cells) {
    if (cell.f === undefined) continue;
    const at = parseCellKey(key);
    if (at === undefined || !flagged(at.row, at.col)) continue;
    anchors.push({ key, cell, at });
  }
  anchors.sort((left, right) => left.at.row - right.at.row || left.at.col - right.at.col);

  const canClaim = (row: number, col: number): boolean => {
    const candidateKey = toCellKey({ row, col });
    return !covered.has(candidateKey) && flagged(row, col) && !hasFormula(sheet, { row, col });
  };

  for (const { key, cell, at } of anchors) {
    let rows = 1;
    while (canClaim(at.row + rows, at.col)) rows += 1;
    let cols = 1;
    while (true) {
      let columnAvailable = true;
      for (let offset = 0; offset < rows; offset += 1) {
        if (!canClaim(at.row + offset, at.col + cols)) {
          columnAvailable = false;
          break;
        }
      }
      if (!columnAvailable) break;
      cols += 1;
    }

    const extent = { start: at, end: { row: at.row + rows - 1, col: at.col + cols - 1 } };
    const anchorShown = source.getCell(at.row, at.col);
    const anchor: CellModel = { ...cell, D: true, F: formatRangeA1(extent) };
    if (anchorShown !== null && anchorShown !== undefined && anchorShown.v !== undefined && anchorShown.v !== null) {
      if (
        anchorShown.v !== anchor.v ||
        anchor.t === 'z' ||
        (typeof anchorShown.v === 'string' && isErrorValue(anchorShown.v))
      ) {
        anchor.v = anchorShown.v;
        anchor.t = valueTypeOf(anchorShown.v, anchorShown.t);
      }
    } else if (typeof anchor.v === 'string' && isErrorValue(anchor.v)) {
      anchor.t = 'e';
    }
    sheet.cells.set(key, anchor);
    covered.add(key);

    for (let row = extent.start.row; row <= extent.end.row; row += 1) {
      for (let col = extent.start.col; col <= extent.end.col; col += 1) {
        if (row === at.row && col === at.col) continue;
        const spilledKey = toCellKey({ row, col });
        const shown = source.getCell(row, col);
        const value = shown?.v ?? undefined;
        covered.add(spilledKey);
        const existing = sheet.cells.get(spilledKey);
        const spilled: CellModel =
          value === undefined
            ? { t: 'z' }
            : { t: valueTypeOf(value, shown?.t), v: value };
        // Style 0 is the table's empty record: carrying it states nothing.
        if (existing?.s !== undefined && existing.s !== 0) spilled.s = existing.s;
        if (existing?.z !== undefined) spilled.z = existing.z;
        sheet.cells.set(spilledKey, spilled);
      }
    }
  }

  // What an earlier spill left, that this one no longer reaches.
  for (const [anchorKey, anchor] of previousSheet?.cells ?? []) {
    if (anchor.D !== true || anchor.F === undefined) continue;
    const range = parseRange(anchor.F);
    if (range === undefined) continue;
    forEachCellInRange(range, (ref) => {
      const key = toCellKey(ref);
      if (key === anchorKey || covered.has(key)) return;
      const before = previousSheet?.cells.get(key);
      const now = sheet.cells.get(key);
      if (before === undefined || now === undefined || now.f !== undefined || before.f !== undefined) return;
      if (before.v !== now.v) return;
      const style = now.s === 0 ? undefined : now.s;
      if (style === undefined && now.z === undefined) sheet.cells.delete(key);
      else sheet.cells.set(key, { t: 'z', ...(style === undefined ? {} : { s: style }), ...(now.z === undefined ? {} : { z: now.z }) });
    });
  }
}

/**
 * Reports whether a cell of the rebuilt worksheet holds a formula.
 *
 * @param sheet Worksheet.
 * @param ref Cell to look at.
 * @returns Whether it holds one.
 */
function hasFormula(sheet: SheetModel, ref: { row: number; col: number }): boolean {
  return sheet.cells.get(toCellKey(ref))?.f !== undefined;
}

/**
 * Rebuilds a model from a Univer snapshot.
 *
 * Cells whose value and formula are unchanged keep the model's own record, which
 * is what preserves cell types and metadata the grid cannot express.
 *
 * @param snapshot Snapshot produced by `fWorkbook.save()`.
 * @param options Previously loaded model, and the sheet the grid currently shows.
 * @returns The refreshed model.
 */
export function fromUniverWorkbook(
  snapshot: IWorkbookData,
  options: { previous?: WorkbookModel; activeSheetId?: string; spillSources?: ReadonlyMap<string, SpillSource> } = {},
): WorkbookModel {
  const previous = options.previous;
  const styleTable = createStyleTable();
  if (previous !== undefined) {
    for (const [name, parts] of previous.styles.preservedElements) {
      styleTable.preservedElements.set(name, [...parts]);
    }
  }
  const sheets: SheetModel[] = [];
  const reservedNames = new Set<string>();
  for (const sheetId of snapshot.sheetOrder) {
    const candidate = snapshot.sheets[sheetId]?.name;
    if (candidate !== undefined && isValidSheetName(candidate)) reservedNames.add(candidate.toLowerCase());
  }
  const assignedNames = new Set<string>();

  for (const sheetId of snapshot.sheetOrder) {
    const source = snapshot.sheets[sheetId];
    if (source === undefined) continue;
    const previousSheet = previous?.sheets.find((sheet) => sheet.id === sheetId);
    const sheet = sheetFromUniver(source, snapshot, styleTable, previousSheet, previous, reservedNames, assignedNames);
    const spills = options.spillSources?.get(sheetId);
    if (spills !== undefined) applySpills(sheet, spills, previousSheet);
    sheets.push(sheet);
  }

  const shownIndex =
    options.activeSheetId === undefined
      ? -1
      : sheets.findIndex((sheet) => sheet.id === options.activeSheetId);
  const activeIndex = shownIndex >= 0 ? shownIndex : previous === undefined ? 0 : Math.max(0, previous.activeSheet);
  return {
    id: snapshot.id,
    sheets: sheets.length > 0 ? sheets : [fallbackSheet()],
    styles: styleTable,
    dateSystem: snapshot.dateSystem === DateSystem.Date1904 ? '1904' : '1900',
    activeSheet: Math.min(activeIndex, Math.max(0, sheets.length - 1)),
    definedNames: (previous?.definedNames ?? []).map((entry) => ({ ...entry })),
    props: previous?.props === undefined ? {} : { ...previous.props },
    // The theme's colours: the grid shows only resolved values, and a themed colour
    // that outlives an edit needs the palette it was resolved against.
    ...(previous?.themePalette === undefined ? {} : { themePalette: [...previous.themePalette] }),
    // The snapshot holds no archive entry, so the parts the grid cannot express
    // are carried over rather than rebuilt — the same rule as for the outline
    // levels and the preserved worksheet elements.
    preservedParts: new Map(previous?.preservedParts ?? []),
    ...(previous?.preservedContentTypes === undefined
      ? {}
      : { preservedContentTypes: previous.preservedContentTypes }),
    preservedWorkbookElements: new Map(
      [...(previous?.preservedWorkbookElements ?? [])].map(([name, parts]) => [name, [...parts]]),
    ),
    // The root's namespace declarations: the grid shows nothing of them, and a
    // preserved attribute that uses one of their prefixes would be invalid
    // without them.
    ...(previous?.preservedWorkbookNamespaces === undefined
      ? {}
      : { preservedWorkbookNamespaces: { ...previous.preservedWorkbookNamespaces } }),
    ...(previous?.preservedWorkbookRelationships === undefined
      ? {}
      : { preservedWorkbookRelationships: previous.preservedWorkbookRelationships.map((entry) => ({ ...entry })) }),
    // Links to other workbooks live in formulas the grid keeps as text: the link
    // list and its cached values are the model's, not the snapshot's.
    ...(previous?.externalLinks === undefined
      ? {}
      : { externalLinks: previous.externalLinks.map((link) => cloneExternalLink(link)) }),
    // Saved imports are definitions the grid knows nothing about.
    ...(previous?.queries === undefined ? {} : { queries: previous.queries.map((query) => cloneQuery(query)) }),
    // Automation scripts are workbook-level definitions.
    ...(previous?.scripts === undefined ? {} : { scripts: previous.scripts.map((script) => cloneScript(script)) }),
  };
}

/**
 * Picks a valid, unique worksheet name when a snapshot sheet carries none or a
 * duplicate name.
 */
function pickSheetName(
  candidate: string | undefined,
  reservedNames: Set<string>,
  assignedNames: Set<string>,
): string {
  if (candidate !== undefined && isValidSheetName(candidate)) {
    const key = candidate.toLowerCase();
    if (!assignedNames.has(key)) {
      assignedNames.add(key);
      return candidate;
    }
  }
  let index = 1;
  while (reservedNames.has(`sheet${index}`) || assignedNames.has(`sheet${index}`)) index += 1;
  const fallback = `Sheet${index}`;
  const key = fallback.toLowerCase();
  reservedNames.add(key);
  assignedNames.add(key);
  return fallback;
}

/**
 * Builds a worksheet from its Univer snapshot.
 *
 * @param source Univer worksheet.
 * @param snapshot Owning workbook snapshot, needed to resolve style ids.
 * @param styleTable Style table being filled.
 * @param previousSheet Same worksheet in the previously loaded model, when any.
 * @returns The model worksheet.
 */
function sheetFromUniver(
  source: Partial<IWorksheetData>,
  snapshot: IWorkbookData,
  styleTable: ReturnType<typeof createStyleTable>,
  previousSheet: SheetModel | undefined,
  previousModel: WorkbookModel | undefined,
  reservedNames: Set<string>,
  assignedNames: Set<string>,
): SheetModel {
  const sheet: SheetModel = {
    id: source.id ?? `sheet-${sheetsFallbackCounter()}`,
    name: pickSheetName(source.name, reservedNames, assignedNames),
    visibility: source.hidden === 1 ? 'hidden' : source.hidden === 2 ? 'veryHidden' : 'visible',
    cells: new Map(),
    merges: (source.mergeData ?? []).map(fromUniverRange),
    panes: (() => {
      const frozenRows = source.freeze?.ySplit ?? 0;
      const frozenCols = source.freeze?.xSplit ?? 0;
      const prevPanes = previousSheet?.panes;
      const keepMeta =
        prevPanes !== undefined &&
        prevPanes.frozenRows === frozenRows &&
        prevPanes.frozenCols === frozenCols;
      return {
        frozenRows,
        frozenCols,
        ...(keepMeta && prevPanes.topLeftCell !== undefined ? { topLeftCell: prevPanes.topLeftCell } : {}),
        ...(keepMeta && prevPanes.activePane !== undefined ? { activePane: prevPanes.activePane } : {}),
        ...(keepMeta && prevPanes.state !== undefined ? { state: prevPanes.state } : {}),
      };
    })(),
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenCols: new Set(),
    hiddenRows: new Set(),
    // Univer's snapshot carries no outline level, so grouping survives a grid
    // round trip by being kept rather than by being read back: a view that
    // cannot show a property must not be able to erase it.
    rowLevels: new Map(previousSheet?.rowLevels ?? []),
    colLevels: new Map(previousSheet?.colLevels ?? []),
    // Same rule for the elements the model carries verbatim: the grid cannot
    // edit conditional formatting or a validation rule, so it must not be able
    // to erase them either.
    preservedElements: new Map([...(previousSheet?.preservedElements ?? [])].map(([name, parts]) => [name, [...parts]])),
    // A drawing, a chart, a comment: the element that names one is kept verbatim,
    // but the relationship is what makes the part reachable — and the writer
    // drops a reference nothing answers, so losing these loses the drawing
    // itself. The grid shows neither, so neither may be erased by it.
    // The root's namespace declarations: the grid shows nothing of them, and the
    // preserved content that uses their prefixes would be invalid XML without
    // them.
    ...(previousSheet?.preservedSheetNamespaces === undefined
      ? {}
      : { preservedSheetNamespaces: { ...previousSheet.preservedSheetNamespaces } }),
    ...(previousSheet?.preservedRelationships === undefined
      ? {}
      : { preservedRelationships: previousSheet.preservedRelationships.map((entry) => ({ ...entry })) }),
    // The grid has no filter to show either: it is kept rather than rebuilt from
    // a snapshot that never mentions it.
    ...(previousSheet?.autoFilter === undefined ? {} : { autoFilter: normalizeRange(previousSheet.autoFilter) }),
    // Univer treats `0` as falsy and replaces it with its built-in fallback
    // (24px = 18pt for row height, 88px/73px for column width), which would
    // silently clobber Excel sheets carrying `<sheetFormatPr defaultRowHeight="0"/>`.
    defaultColWidth:
      previousSheet?.defaultColWidth === 0 &&
      (source.defaultColumnWidth === undefined ||
        source.defaultColumnWidth === 0 ||
        source.defaultColumnWidth === 88 ||
        source.defaultColumnWidth === 73)
        ? 0
        : pixelsToCharacters(source.defaultColumnWidth ?? charactersToPixels(8.43)),
    defaultRowHeight:
      previousSheet?.defaultRowHeight === 0 &&
      (source.defaultRowHeight === undefined ||
        source.defaultRowHeight === 0 ||
        source.defaultRowHeight === 24 ||
        source.defaultRowHeight === 19)
        ? 0
        : pixelsToPoints(source.defaultRowHeight ?? pointsToPixels(15)),
  };
  if (source.tabColor !== undefined && source.tabColor !== '') {
    const previousTabColor = previousSheet?.tabColor;
    if (previousTabColor !== undefined && argbToHex(previousTabColor) === argbToHex(source.tabColor)) {
      sheet.tabColor = previousTabColor;
    } else {
      const converted = hexToArgb(source.tabColor);
      if (converted !== undefined) sheet.tabColor = converted;
    }
  }

  // Settings the grid has no switch for are kept from the model rather than
  // dropped. Univer shows the gridlines, the zoom, and the direction — the three
  // above — and none of the rest, so a fresh sheet would silently put back what
  // the file said. The rule is the one already used for the outline levels: what
  // a view cannot show, it must not be able to erase.
  copyUnshown(previousSheet, sheet);
  if (previousModel !== undefined) {
    if (previousSheet?.colStyles !== undefined && previousSheet.colStyles.size > 0) {
      const remapped = new Map<number, number>();
      for (const [col, styleIndex] of previousSheet.colStyles) {
        remapped.set(col, internStyle(styleTable, resolveStyle(previousModel, styleIndex)));
      }
      sheet.colStyles = remapped;
    }
    if (previousSheet?.rowStyles !== undefined && previousSheet.rowStyles.size > 0) {
      const remapped = new Map<number, number>();
      for (const [row, styleIndex] of previousSheet.rowStyles) {
        remapped.set(row, internStyle(styleTable, resolveStyle(previousModel, styleIndex)));
      }
      sheet.rowStyles = remapped;
    }
  }

  // View settings, read back through the rule above: the snapshot states all
  // three, so a value that did not move is kept as the model stated it (or left
  // unstated), and a value that moved is the user's doing and is written down.
  const statedGridLines = previousSheet?.showGridLines;
  const shownGridLines =
    source.showGridlines === undefined ? (statedGridLines ?? true) : Number(source.showGridlines) !== BooleanNumber.FALSE;
  const gridLines = viewSetting(statedGridLines ?? true, shownGridLines, statedGridLines);
  if (gridLines !== undefined) sheet.showGridLines = gridLines;

  const statedRightToLeft = previousSheet?.rightToLeft;
  const shownRightToLeft =
    source.rightToLeft === undefined ? (statedRightToLeft ?? false) : Number(source.rightToLeft) === BooleanNumber.TRUE;
  const rightToLeft = viewSetting(statedRightToLeft ?? false, shownRightToLeft, statedRightToLeft);
  if (rightToLeft !== undefined) sheet.rightToLeft = rightToLeft;

  const statedZoom = previousSheet?.zoomScale;
  const shownZoom = source.zoomRatio === undefined ? (statedZoom ?? DEFAULT_ZOOM_PERCENT) : Math.round(source.zoomRatio * 100);
  if (shownZoom > 0) {
    const zoom = viewSetting(statedZoom ?? DEFAULT_ZOOM_PERCENT, shownZoom, statedZoom);
    if (zoom !== undefined) sheet.zoomScale = zoom;
  } else if (statedZoom !== undefined) {
    // A zoom the grid cannot report is not a setting: what the model held stays,
    // because erasing it would leave the file with a zoom nobody chose.
    sheet.zoomScale = statedZoom;
  }

  // The snapshot types index cells by row and column number; the model keys them
  // by A1 text, so the entries are read as strings.
  const cellData = (source.cellData ?? {}) as Record<string, Record<string, ICellData>>;
  for (const [rowIndex, row] of Object.entries(cellData)) {
    for (const [columnIndex, rawCell] of Object.entries(row)) {
      if (rawCell === null || rawCell === undefined) continue;
      const key = toCellKey({ row: Number(rowIndex), col: Number(columnIndex) });
      const previousCell = previousSheet?.cells.get(key);
      // The grid hands back, for a cell nobody formatted, the very object it was
      // given: comparing the two by reference answers the question for nothing.
      // Everything else — resolving the model's own style and comparing it by
      // content — is left for the times that answer is no.
      const hasCellFormat = previousCell?.z !== undefined && previousCell.z !== '';
      const sentStyle = previousCell?.s === undefined ? undefined : snapshot.styles[styleId(previousCell.s)];
      const gridStyle = univerStyleFrom(rawCell, snapshot.styles);
      const styleUnmoved =
        previousCell !== undefined &&
        ((!hasCellFormat && gridStyle === sentStyle) || unmovedByContent(previousModel, previousCell, gridStyle));
      // Only intern once we know whether the style moved, so unchanged styles do
      // not leave orphan entries in `styleTable.cellXfs` and unstyled cells do
      // not acquire `s: 0`.
      let style: number | undefined;
      let styleOfCell: CellStyleModel | undefined;
      if (styleUnmoved) {
        style =
          previousCell.s === undefined || previousModel === undefined
            ? undefined
            : internStyle(styleTable, resolveStyle(previousModel, previousCell.s));
      } else {
        styleOfCell = carryUnshown(
          fromUniverStyle(rawCell.s, snapshot.styles),
          previousCell,
          previousModel,
        );
        style = styleOfCell === undefined ? undefined : internStyle(styleTable, styleOfCell);
      }
      const cell = cellFromUniver(rawCell, style, previousCell, styleUnmoved, styleOfCell?.numFmt);
      sheet.cells.set(key, cell);
    }
  }

  for (const [index, data] of Object.entries(source.rowData ?? {})) {
    if (data?.h !== undefined) sheet.rowHeights.set(Number(index), pixelsToPoints(data.h));
    if (data?.hd === BooleanNumber.TRUE) sheet.hiddenRows.add(Number(index));
  }
  for (const [index, data] of Object.entries(source.columnData ?? {})) {
    if (data?.w !== undefined) sheet.colWidths.set(Number(index), pixelsToCharacters(data.w));
    if (data?.hd === BooleanNumber.TRUE) sheet.hiddenCols.add(Number(index));
  }

  return sheet;
}

let fallbackCounter = 0;

/**
 * Produces a worksheet identifier for a snapshot that carries none.
 *
 * @returns A process-unique identifier.
 */
function sheetsFallbackCounter(): string {
  fallbackCounter += 1;
  return `${fallbackCounter.toString(36)}`;
}

/**
 * Builds a worksheet when a snapshot claims to have none, so that the model
 * invariant "at least one worksheet" always holds.
 *
 * @returns An empty worksheet.
 */
function fallbackSheet(): SheetModel {
  return {
    id: `sheet-empty-${sheetsFallbackCounter()}`,
    name: 'Sheet1',
    visibility: 'visible',
    cells: new Map(),
    merges: [],
    panes: { frozenRows: 0, frozenCols: 0 },
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenCols: new Set(),
    hiddenRows: new Set(),
    rowLevels: new Map(),
    colLevels: new Map(),
    preservedElements: new Map(),
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
  };
}

/**
 * Builds one model cell from its Univer record.
 *
 * @param source Univer cell.
 * @param style Interned style index, when the cell is styled.
 * @param previous Same cell in the previously loaded model, when any.
 * @param styleUnmoved Whether the grid left the cell's formatting unchanged.
 * @param shownNumFmt Number format rebuilt from the grid when the style moved.
 * @returns The model cell.
 */
function cellFromUniver(
  source: ICellData,
  style: number | undefined,
  previous: CellModel | undefined,
  styleUnmoved: boolean,
  shownNumFmt: string | undefined,
): CellModel {
  const formula = formulaFromUniver(source.f);
  const value = source.v ?? undefined;
  const keepCellFormat =
    previous?.z !== undefined && (styleUnmoved || shownNumFmt === previous.z);

  if (previous !== undefined && previous.v === value && previous.f === formula) {
    // The grid only reports what it changed; everything else keeps its record.
    if (style === previous.s && (previous.z === undefined || keepCellFormat)) {
      if (previous.l === undefined && previous.richText === undefined) return previous;
      return {
        ...previous,
        ...(previous.l === undefined ? {} : { l: { ...previous.l } }),
        ...(previous.richText === undefined ? {} : { richText: cloneRichTextRuns(previous.richText) }),
      };
    }
    const copy: CellModel = { ...previous };
    if (previous.l !== undefined) copy.l = { ...previous.l };
    if (previous.richText !== undefined) copy.richText = cloneRichTextRuns(previous.richText);
    if (style === undefined) delete copy.s;
    else copy.s = style;
    if (!keepCellFormat) delete copy.z;
    return copy;
  }

  const type = valueTypeOf(value, source.t);
  const cell: CellModel = { t: type };
  if (value !== undefined) cell.v = value;
  if (formula !== undefined) cell.f = formula;
  if (source.fd === BooleanNumber.TRUE) cell.D = true;
  if (source.ref != null && source.ref !== '') cell.F = source.ref;
  if (style !== undefined) cell.s = style;
  if (keepCellFormat && previous?.z !== undefined) cell.z = previous.z;
  if (previous?.l !== undefined) cell.l = { ...previous.l };
  return cell;
}

/**
 * Renders a style so that two of them can be compared as text.
 *
 * Key order is the order the properties were set in, which says nothing about
 * what a cell looks like: sorting it away is what makes the comparison speak
 * about the style rather than about how it was built.
 *
 * @param style Style to render, when there is one.
 * @returns A stable form, `''` for a style that states nothing.
 */
function univerStyleKey(style: IStyleData | null | undefined): string {
  return style === null || style === undefined ? '' : JSON.stringify(withSortedKeys(style));
}

/**
 * Renders a value with the keys of every object it holds in a fixed order.
 *
 * @param value Value to render.
 * @returns The same value, with its objects rebuilt in order.
 */
function withSortedKeys(value: unknown): unknown {
  if (value === null || typeof value !== 'object') return value;
  if (Array.isArray(value)) return value.map(withSortedKeys);
  return Object.fromEntries(
    Object.entries(value as Record<string, unknown>)
      .sort(([left], [right]) => left.localeCompare(right))
      .map(([key, nested]) => [key, withSortedKeys(nested)]),
  );
}

/**
 * Infers the model cell type from a grid value.
 *
 * @param value Grid value.
 * @param declared Type the grid declared, when it declared one.
 * @returns The model cell type.
 */
function valueTypeOf(
  value: string | number | boolean | undefined,
  declared: CellValueType | null | undefined | void,
): CellType {
  if (value === undefined || value === null) return 'z';
  if (typeof value === 'string' && isErrorValue(value)) return 'e';
  switch (declared) {
    case CellValueType.NUMBER:
      return 'n';
    case CellValueType.BOOLEAN:
      return 'b';
    case CellValueType.STRING:
      return 's';
    default:
      if (typeof value === 'number') return 'n';
      if (typeof value === 'boolean') return 'b';
      return 's';
  }
}

/**
 * Strips the leading `=` the grid stores on formulas.
 *
 * @param formula Grid formula text.
 * @returns The model formula, or `undefined` when the cell holds none.
 */
function formulaFromUniver(formula: string | null | undefined | void): string | undefined {
  if (formula === null || formula === undefined || formula === '') return undefined;
  return formula.startsWith('=') ? formula.slice(1) : formula;
}
