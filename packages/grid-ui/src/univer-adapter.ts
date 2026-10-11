/**
 * Conversion between the CellForge document model and Univer's workbook snapshot.
 *
 * Ownership rule: the model is the source of truth for anything the grid does
 * not represent. Loading pushes the model into Univer; reading back takes the
 * cells, styles, merges, and layout from Univer and keeps the rest of the loaded
 * model untouched, so a field the grid never exposes cannot be erased by an edit.
 */

import {
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  DateSystem,
  HorizontalAlign,
  LocaleType,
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
  createStyleTable,
  internStyle,
  isValidSheetName,
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  parseCellKey,
  toCellKey,
  type BordersModel,
  type CellModel,
  type CellStyleModel,
  type CellType,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

/** Letter case of the palette both sides use. */
const HEX_COLOR_PATTERN = /^#?([0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/;

/** Univer sizes rows and columns in pixels; Excel stores points and characters. */
const POINTS_PER_INCH = 72;
const SCREEN_DPI = 96;

/** Excel derives a column width in characters from a pixel width with this offset. */
const COLUMN_WIDTH_CHARACTER_PIXELS = 7;
const COLUMN_WIDTH_PADDING_PIXELS = 5;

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

/**
 * Converts one border edge to Univer's border descriptor.
 *
 * @param edge Border edge from the model.
 * @returns The Univer descriptor, or `undefined` when the edge has no style.
 */
function toUniverBorderEdge(
  edge: { style?: string; color?: string } | undefined,
): { s: BorderStyleTypes; cl: { rgb: string } } | undefined {
  if (edge?.style === undefined) return undefined;
  const name = edge.style.toUpperCase().replace(/-/g, '_') as keyof typeof BorderStyleTypes;
  const style = BorderStyleTypes[name];
  return {
    s: typeof style === 'number' ? style : BorderStyleTypes.THIN,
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
    if (style.font.underline === true) converted.ul = { s: BooleanNumber.TRUE };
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
    if (Object.keys(border).length > 0) converted.bd = border;
  }

  if (style.alignment !== undefined) {
    const horizontal = alignmentToUniver(style.alignment.horizontal);
    if (horizontal !== undefined) converted.ht = horizontal;
    const vertical = verticalToUniver(style.alignment.vertical);
    if (vertical !== undefined) converted.vt = vertical;
    if (style.alignment.wrapText === true) converted.tb = WrapStrategy.WRAP;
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
  if (resolved.ul != null) font.underline = true;
  if (resolved.st != null) font.strike = true;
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
  const name = BorderStyleTypes[edge.s];
  const style = typeof name === 'string' ? name.toLowerCase().replace(/_/g, '-') : 'thin';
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
  for (const [index, height] of sheet.rowHeights) rowData[index] = { h: pointsToPixels(height) };
  for (const index of sheet.hiddenRows) rowData[index] = { ...(rowData[index] ?? {}), hd: BooleanNumber.TRUE };

  const columnData: Record<number, { w?: number; hd?: BooleanNumber }> = {};
  for (const [index, width] of sheet.colWidths) columnData[index] = { w: charactersToPixels(width) };
  for (const index of sheet.hiddenCols) columnData[index] = { ...(columnData[index] ?? {}), hd: BooleanNumber.TRUE };

  const worksheet: Partial<IWorksheetData> = {
    id: sheet.id,
    name: sheet.name,
    tabColor: sheet.tabColor ?? '',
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
    showGridlines: BooleanNumber.TRUE,
    rightToLeft: BooleanNumber.FALSE,
    zoomRatio: 1,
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
  options: { previous?: WorkbookModel; activeSheetId?: string } = {},
): WorkbookModel {
  const previous = options.previous;
  const styleTable = createStyleTable();
  const sheets: SheetModel[] = [];

  for (const sheetId of snapshot.sheetOrder) {
    const source = snapshot.sheets[sheetId];
    if (source === undefined) continue;
    const previousSheet = previous?.sheets.find((sheet) => sheet.id === sheetId);
    const sheet = sheetFromUniver(source, snapshot, styleTable, previousSheet);
    sheets.push(sheet);
  }

  const shownIndex = options.activeSheetId === undefined ? -1 : snapshot.sheetOrder.indexOf(options.activeSheetId);
  const activeIndex = shownIndex >= 0 ? shownIndex : previous === undefined ? 0 : Math.max(0, previous.activeSheet);
  return {
    id: snapshot.id,
    sheets: sheets.length > 0 ? sheets : [fallbackSheet()],
    styles: styleTable,
    dateSystem: snapshot.dateSystem === DateSystem.Date1904 ? '1904' : '1900',
    activeSheet: Math.min(activeIndex, Math.max(0, sheets.length - 1)),
    definedNames: previous?.definedNames ?? [],
    props: previous?.props ?? {},
  };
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
): SheetModel {
  const sheet: SheetModel = {
    id: source.id ?? `sheet-${sheetsFallbackCounter()}`,
    name: isValidSheetName(source.name ?? '') ? source.name! : 'Sheet',
    visibility: source.hidden === 1 ? 'hidden' : source.hidden === 2 ? 'veryHidden' : 'visible',
    cells: new Map(),
    merges: (source.mergeData ?? []).map(fromUniverRange),
    panes: {
      frozenRows: source.freeze?.ySplit ?? 0,
      frozenCols: source.freeze?.xSplit ?? 0,
    },
    colWidths: new Map(),
    rowHeights: new Map(),
    hiddenCols: new Set(),
    hiddenRows: new Set(),
    defaultColWidth: pixelsToCharacters(source.defaultColumnWidth ?? charactersToPixels(8.43)),
    defaultRowHeight: pixelsToPoints(source.defaultRowHeight ?? pointsToPixels(15)),
  };
  if (source.tabColor !== undefined && source.tabColor !== '') sheet.tabColor = source.tabColor;

  // The snapshot types index cells by row and column number; the model keys them
  // by A1 text, so the entries are read as strings.
  const cellData = (source.cellData ?? {}) as Record<string, Record<string, ICellData>>;
  for (const [rowIndex, row] of Object.entries(cellData)) {
    for (const [columnIndex, rawCell] of Object.entries(row)) {
      if (rawCell === null || rawCell === undefined) continue;
      const key = toCellKey({ row: Number(rowIndex), col: Number(columnIndex) });
      const styleOfCell = fromUniverStyle(rawCell.s, snapshot.styles);
      const styleIndex = styleOfCell === undefined ? undefined : internStyle(styleTable, styleOfCell);
      const cell = cellFromUniver(key, rawCell, styleIndex, previousSheet?.cells.get(key));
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
    defaultColWidth: 8.43,
    defaultRowHeight: 15,
  };
}

/**
 * Builds one model cell from its Univer record.
 *
 * @param key A1 key of the cell.
 * @param source Univer cell.
 * @param styleIndex Interned style index, when the cell is styled.
 * @param previous Same cell in the previously loaded model, when any.
 * @returns The model cell.
 */
function cellFromUniver(
  key: string,
  source: ICellData,
  styleIndex: number | undefined,
  previous: CellModel | undefined,
): CellModel {
  const formula = formulaFromUniver(source.f);
  const value = source.v ?? undefined;

  if (previous !== undefined && previous.v === value && previous.f === formula) {
    // The grid only reports what it changed; everything else keeps its record.
    return styleIndex === previous.s ? previous : { ...previous, ...(styleIndex === undefined ? {} : { s: styleIndex }) };
  }

  const type = valueTypeOf(value, source.t);
  const cell: CellModel = { t: type };
  if (value !== undefined) cell.v = value;
  if (formula !== undefined) cell.f = formula;
  if (source.fd === BooleanNumber.TRUE) cell.D = true;
  if (source.ref != null && source.ref !== '') cell.F = source.ref;
  if (styleIndex !== undefined) cell.s = styleIndex;
  return cell;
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
