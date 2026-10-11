/**
 * Document model of a workbook.
 *
 * The model is the single source of truth of the application: the canvas grid
 * and the formula engine are views over it, and `@cellforge/xlsx-io` maps it to
 * and from `.xlsx` bytes. It has no DOM and no Node dependency so that the same
 * code runs in the renderer, in a worker, and in tests.
 *
 * Cells are stored sparsely: a `Map` keyed by A1 text, so a worksheet with a
 * million empty cells costs nothing.
 */

import type { CellKey, CellRange } from './address.js';

/**
 * Cell value discriminant, matching the ECMA-376 / SheetJS conventions.
 *
 * - `n` number
 * - `s` string
 * - `b` boolean
 * - `e` error value
 * - `d` serial date number stored in `v` as a number, never as a `Date`
 * - `z` styled but empty cell, the `<c r="A1" s="3"/>` case Excel writes when a
 *   format is applied to a blank cell
 */
export type CellType = 'n' | 's' | 'b' | 'e' | 'd' | 'z';

/**
 * Error values Excel stores as a cell value.
 *
 * `#N/A` is the only member without a trailing exclamation mark; that asymmetry
 * is Excel's, not a typo.
 */
export const EXCEL_ERROR_VALUES = [
  '#NULL!',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#N/A',
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#CONNECT!',
  '#UNKNOWN!',
] as const;

/** A cell value that renders as an error. */
export type ErrorValue = (typeof EXCEL_ERROR_VALUES)[number];

/** Number of the sheet's row that a serial date counts from, per date system. */
export type DateSystem = '1900' | '1904';

/** Hyperlink attached to a cell. */
export interface HyperlinkModel {
  /** External URL, or an internal target such as `#Sheet2!A1`. */
  target: string;
  /** Optional tooltip Excel shows on hover. */
  tooltip?: string;
}

/**
 * One cell.
 *
 * `f` holds the formula text without its leading `=`. `w` is Excel's cached
 * display text: it is informative only and is always regenerated on write.
 */
export interface CellModel {
  t: CellType;
  v?: number | string | boolean;
  f?: string;
  /** Array formula range for legacy CSE formulas (`F` in SheetJS terms). */
  F?: string;
  /** `true` for a dynamic-array formula, which spills from the anchor cell. */
  D?: boolean;
  /** Number format code applied to this cell, for example `#,##0.00`. */
  z?: string;
  /** Index into `WorkbookModel.styles.cellXfs`. */
  s?: number;
  /** Cached display text as Excel last wrote it. */
  w?: string;
  l?: HyperlinkModel;
}

/** Font attributes of a style. */
export interface FontModel {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** ARGB or RGB hex, for example `FFFF0000`. */
  color?: string;
}

/** Fill attributes of a style. */
export interface FillModel {
  /** Excel pattern name, `solid` being the common case. */
  pattern?: string;
  fgColor?: string;
  bgColor?: string;
}

/** One side of a cell border. */
export interface BorderEdgeModel {
  /** Border line style, for example `thin`, `medium`, `dashed`. */
  style?: string;
  color?: string;
}

/** Border attributes of a style. */
export interface BordersModel {
  top?: BorderEdgeModel;
  right?: BorderEdgeModel;
  bottom?: BorderEdgeModel;
  left?: BorderEdgeModel;
  diagonal?: BorderEdgeModel;
}

/** Text placement attributes of a style. */
export interface AlignmentModel {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
  /** Degrees, 0-180 or 255 for stacked text. */
  textRotation?: number;
  indent?: number;
}

/**
 * A cell format record, shared by every cell that refers to it.
 *
 * Styles are interned in `WorkbookModel.styles.cellXfs` so that formatting a
 * large block of cells does not duplicate the description per cell.
 */
export interface CellStyleModel {
  font?: FontModel;
  fill?: FillModel;
  border?: BordersModel;
  alignment?: AlignmentModel;
  /** Number format code owned by the style, used when the cell has no own `z`. */
  numFmt?: string;
}

/** The workbook-level style table. */
export interface StyleTableModel {
  cellXfs: CellStyleModel[];
}

/** Worksheet visibility, mirrored from `<sheet state="...">`. */
export type SheetVisibility = 'visible' | 'hidden' | 'veryHidden';

/** Frozen pane counts measured in rows and columns. */
export interface FrozenPanesModel {
  frozenRows: number;
  frozenCols: number;
}

/** One worksheet. */
export interface SheetModel {
  /** Stable identity, used by selection and by the view layer. */
  id: string;
  name: string;
  visibility: SheetVisibility;
  /** Sparse cell storage keyed by A1 text. */
  cells: Map<CellKey, CellModel>;
  merges: CellRange[];
  panes: FrozenPanesModel;
  /** Column index to width in Excel character units. */
  colWidths: Map<number, number>;
  /** Row index to height in points. */
  rowHeights: Map<number, number>;
  hiddenCols: Set<number>;
  hiddenRows: Set<number>;
  autoFilter?: CellRange;
  /** Tab colour as RGB hex. */
  tabColor?: string;
  defaultColWidth: number;
  defaultRowHeight: number;
}

/** A workbook- or sheet-scoped defined name. */
export interface DefinedNameModel {
  name: string;
  /** Formula text such as `Feuil1!$A$1:$B$7`. */
  refersTo: string;
  /** Set for sheet-scoped names; omitted for workbook scope. */
  sheetId?: string;
  hidden?: boolean;
}

/** Document properties written to `docProps`. */
export interface DocumentPropsModel {
  title?: string;
  subject?: string;
  creator?: string;
  lastModifiedBy?: string;
  created?: string;
  modified?: string;
  keywords?: string;
  description?: string;
}

/** A whole workbook. */
export interface WorkbookModel {
  /**
   * Stable identity of the document.
   *
   * It survives a clone, because a clone is a snapshot of the same document for
   * undo, and it is what the grid uses to label the unit it renders.
   */
  id: string;
  sheets: SheetModel[];
  styles: StyleTableModel;
  /**
   * Date epoch of the file.
   *
   * Serial numbers are never converted to JavaScript `Date` values on the model
   * path; only the number and this flag are stored, which keeps time zones out
   * of the data.
   */
  dateSystem: DateSystem;
  /** Index of the sheet shown when the workbook opens. */
  activeSheet: number;
  definedNames: DefinedNameModel[];
  props: DocumentPropsModel;
}
