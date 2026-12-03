/**
 * Structural mirror of the `xlsx-format` object model.
 *
 * The library does not export its interfaces, so the parts this package uses are
 * declared here from its documented shape and treated as an external boundary:
 * reads are narrowed defensively, writes are built from these types only.
 */

/** A colour as the reader reports it. */
export interface XlsxColor {
  rgb?: string;
  argb?: string;
}

/** Cell font, as read and written. */
export interface XlsxFont {
  name?: string;
  size?: number;
  bold?: boolean;
  color?: XlsxColor;
}

/** Cell fill. Only `solid` is written by the library. */
export interface XlsxFill {
  patternType?: string;
  fgColor?: XlsxColor;
  bgColor?: XlsxColor;
}

/** One border side. The library writes `thin` and `medium` only. */
export interface XlsxBorderSide {
  style?: string;
  color?: XlsxColor;
}

/** Cell borders. */
export interface XlsxBorder {
  top?: XlsxBorderSide;
  right?: XlsxBorderSide;
  bottom?: XlsxBorderSide;
  left?: XlsxBorderSide;
}

/** Cell alignment. */
export interface XlsxAlignment {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
}

/** A cell format record. */
export interface XlsxCellStyle {
  font?: XlsxFont;
  fill?: XlsxFill;
  border?: XlsxBorder;
  alignment?: XlsxAlignment;
  numFmt?: string | number;
}

/** A cell. `t` mirrors the ECMA-376 primitive types this application also uses. */
export interface XlsxCell {
  v?: string | number | boolean | Date;
  w?: string;
  t: 'b' | 'n' | 'e' | 's' | 'd' | 'z';
  f?: string;
  F?: string;
  D?: boolean;
  z?: string | number;
  s?: XlsxCellStyle;
  l?: { Target: string; Tooltip?: string };
}

/** Column metadata. */
export interface XlsxColInfo {
  hidden?: boolean;
  width?: number;
  wpx?: number;
  wch?: number;
  level?: number;
}

/** Row metadata. */
export interface XlsxRowInfo {
  hidden?: boolean;
  hpx?: number;
  hpt?: number;
  level?: number;
}

/** A range in the library's zero-based coordinates. */
export interface XlsxRange {
  s: { c: number; r: number };
  e: { c: number; r: number };
}

/** Sheet view, used for frozen panes. */
export interface XlsxSheetView {
  state?: string;
  xSplit?: number;
  ySplit?: number;
  topLeftCell?: string;
}

/** Auto-filter definition. */
export interface XlsxAutoFilter {
  ref?: string;
}

/** A worksheet: cells keyed by A1 address, plus `!`-prefixed metadata. */
export interface XlsxWorksheet {
  [cell: string]: unknown;
  '!ref'?: string;
  '!cols'?: XlsxColInfo[];
  '!rows'?: XlsxRowInfo[];
  '!merges'?: XlsxRange[];
  '!views'?: XlsxSheetView[];
  '!autofilter'?: XlsxAutoFilter;
}

/** Sheet metadata inside the workbook record. */
export interface XlsxSheetProps {
  name?: string;
  Hidden?: 0 | 1 | 2;
}

/** A defined name. */
export interface XlsxDefinedName {
  Name: string;
  Ref: string;
  Sheet?: number;
  Comment?: string;
  Hidden?: boolean;
}

/** Workbook-level records. */
export interface XlsxWorkbookRecord {
  Sheets?: XlsxSheetProps[];
  Names?: XlsxDefinedName[];
  WBProps?: { date1904?: boolean };
}

/** Document properties. */
export interface XlsxProperties {
  Title?: string;
  Subject?: string;
  Author?: string;
  Creator?: string;
  LastAuthor?: string;
  LastModifiedBy?: string;
  CreatedDate?: Date | string;
  ModifiedDate?: Date | string;
  Keywords?: string;
  Comments?: string;
  Description?: string;
}

/** The workbook object the library reads and writes. */
export interface XlsxWorkbook {
  Sheets: Record<string, XlsxWorksheet>;
  SheetNames: string[];
  Props?: XlsxProperties;
  Workbook?: XlsxWorkbookRecord;
}

/** Metadata keys of a worksheet, as opposed to cell addresses. */
export function isWorksheetMetadataKey(key: string): boolean {
  return key.startsWith('!');
}
