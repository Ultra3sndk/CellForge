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

/** One styled text segment inside a rich-text cell (`<si><r><rPr>...<t>...</r></si>`). */
export interface RichTextRunModel {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** RGB or ARGB hex colour (e.g. `D14343` or `FFD14343`). */
  color?: string;
  fontName?: string;
  fontSize?: number;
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
  /**
   * `true` for a dynamic-array formula, which spills from the anchor cell. The
   * anchor states its spill range in `F` (its own cell when the result is a single
   * value), and the cells it filled hold plain values; a file writes it as an array
   * formula marked `cm="1"`. A `D` cell without `F` is kept, but Excel reads it as an
   * ordinary formula.
   */
  D?: boolean;
  /** Number format code applied to this cell, for example `#,##0.00`. */
  z?: string;
  /** Index into `WorkbookModel.styles.cellXfs`. */
  s?: number;
  /** Cached display text as Excel last wrote it. */
  w?: string;
  l?: HyperlinkModel;
  /** Optional intra-cell rich text runs; `v` stays the concatenated plain text. */
  richText?: RichTextRunModel[];
}

/**
 * A colour taken from the workbook theme.
 *
 * Excel names it by slot rather than by value, so changing the theme recolours
 * every cell that uses it. `theme` is the file's own index: 0 light 1, 1 dark 1,
 * 2 light 2, 3 dark 2, 4–9 accents 1–6, 10 hyperlink, 11 followed hyperlink.
 * Wherever a theme reference is stored, the sibling `color` / `fgColor` /
 * `bgColor` holds the value it resolved to when it was read or set, so a view
 * that does not know themes still draws the right colour.
 */
export interface ThemeColorModel {
  /** Theme slot, 0–11. */
  theme: number;
  /** Lightening (positive) or darkening (negative), -1…1; absent means none. */
  tint?: number;
}

/** Underline styles beyond the single line `FontModel.underline` states. */
export type UnderlineStyle = 'double' | 'singleAccounting' | 'doubleAccounting';

/** Font attributes of a style. */
export interface FontModel {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  /** Underlined; the line is single unless {@link FontModel.underlineStyle} says otherwise. */
  underline?: boolean;
  /** Double and accounting underlines; only meaningful with `underline: true`. */
  underlineStyle?: UnderlineStyle;
  strike?: boolean;
  /** Superscript or subscript (`vertAlign`); absent means the text sits on the baseline. */
  vertAlign?: 'superscript' | 'subscript';
  /** ARGB or RGB hex, for example `FFFF0000`. */
  color?: string;
  /** Theme slot the colour comes from, when it does; `color` then holds its resolved value. */
  colorTheme?: ThemeColorModel;
}

/** One colour stop of a gradient. */
export interface GradientStopModel {
  /** Position along the gradient, 0…1. */
  position: number;
  /** ARGB hex (the resolved value when the stop uses the theme). */
  color?: string;
  /** Theme slot, when the stop takes its colour from the theme. */
  theme?: ThemeColorModel;
}

/**
 * A gradient fill (`<gradientFill>`).
 *
 * A `linear` gradient runs along `degree`; a `path` gradient radiates from the
 * rectangle `left`/`right`/`top`/`bottom` (fractions of the cell).
 */
export interface GradientFillModel {
  /** `linear` when absent, as in the file. */
  type?: 'linear' | 'path';
  /** Angle of a linear gradient, in degrees. */
  degree?: number;
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  stops: GradientStopModel[];
}

/** Fill attributes of a style. */
export interface FillModel {
  /** Excel pattern name, `solid` being the common case. */
  pattern?: string;
  fgColor?: string;
  bgColor?: string;
  /** Theme slot of the foreground colour, with `fgColor` as its resolved value. */
  fgTheme?: ThemeColorModel;
  /** Theme slot of the background colour, with `bgColor` as its resolved value. */
  bgTheme?: ThemeColorModel;
  /**
   * Gradient, instead of a pattern. `fgColor` then holds the first stop, which
   * is what a view that cannot draw gradients shows.
   */
  gradient?: GradientFillModel;
}

/** One side of a cell border. */
export interface BorderEdgeModel {
  /** Border line style, for example `thin`, `medium`, `dashed`. */
  style?: string;
  color?: string;
  /** Theme slot the colour comes from; `color` holds its resolved value. */
  colorTheme?: ThemeColorModel;
}

/** Border attributes of a style. */
export interface BordersModel {
  top?: BorderEdgeModel;
  right?: BorderEdgeModel;
  bottom?: BorderEdgeModel;
  left?: BorderEdgeModel;
  /**
   * Diagonal edge.
   *
   * The edge alone draws nothing: Excel needs at least one of the two
   * directions, which is why they are part of the model rather than implied.
   */
  diagonal?: BorderEdgeModel;
  /** Draw the diagonal from the bottom-left corner to the top-right one. */
  diagonalUp?: boolean;
  /** Draw the diagonal from the top-left corner to the bottom-right one. */
  diagonalDown?: boolean;
}

/**
 * Text placement attributes of a style.
 *
 * Values are the format's own: `horizontal` accepts `general`, `left`,
 * `center`, `right`, `fill`, `justify`, `centerContinuous`, and `distributed`;
 * `vertical` accepts `top`, `middle`, `bottom`, `justify`, and `distributed`,
 * with `middle` standing for the file's `center`.
 */
export interface AlignmentModel {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
  /** Degrees, 0-180 or 255 for stacked text. */
  textRotation?: number;
  /** Indent steps, 0-250; only meaningful for left, right, and distributed. */
  indent?: number;
  /** Let Excel shrink the text to fit the column instead of clipping it. */
  shrinkToFit?: boolean;
  /** 0 for context, 1 for left-to-right, 2 for right-to-left. */
  readingOrder?: number;
}

/** Cell protection flags (`<protection locked="..." hidden="..."/>`). */
export interface CellProtectionModel {
  /** Whether the cell is locked when sheet protection is active (Excel default is `true`). */
  locked?: boolean;
  /** Whether the cell's formula is hidden when sheet protection is active (Excel default is `false`). */
  hidden?: boolean;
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
  /** Cell-level protection flags (`locked` / `hidden`). */
  protection?: CellProtectionModel;
}

/** The workbook-level style table. */
export interface StyleTableModel {
  cellXfs: CellStyleModel[];
  /**
   * Style parts this model does not interpret, kept verbatim.
   *
   * A conditional formatting rule points at a differential format held in
   * `<dxfs>`. Regenerating `styles.xml` without them would leave every preserved
   * rule pointing at a format that no longer exists — a broken file, which is
   * worse than a reduced one.
   */
  preservedElements: Map<string, string[]>;
}

/** Worksheet visibility, mirrored from `<sheet state="...">`. */
export type SheetVisibility = 'visible' | 'hidden' | 'veryHidden';

/** Frozen pane counts measured in rows and columns. */
export interface FrozenPanesModel {
  frozenRows: number;
  frozenCols: number;
  /** Non-default top-left cell of the unfrozen pane (`<pane topLeftCell="..."/>`), when scrolled. */
  topLeftCell?: string;
  /** Active pane name (`bottomLeft`, `topRight`, `bottomRight`), when stated by the file. */
  activePane?: string;
  /** Exact OOXML frozen state (`'frozen'` or `'frozenSplit'`); absent implies `'frozen'`. */
  state?: 'frozen' | 'frozenSplit';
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
  /** Row index to outline level, for rows inside a collapsible group.
   *
   * Level 0 is an ungrouped row and is therefore absent; a stored level is
   * always 1 or more.
   */
  rowLevels: Map<number, number>;
  /** Column index to outline level, for columns inside a collapsible group. */
  colLevels: Map<number, number>;
  /** Column index to default style index (`WorkbookModel.styles.cellXfs`) from `<col style="..."/>`. */
  colStyles?: Map<number, number>;
  /** Row index to default style index (`WorkbookModel.styles.cellXfs`) from `<row s="..." customFormat="1"/>`. */
  rowStyles?: Map<number, number>;
  /**
   * Worksheet elements this model does not interpret, kept verbatim.
   *
   * Conditional formatting, data validation, and sheet protection have no
   * representation here — the interface cannot edit them — but dropping them on
   * save would destroy work the user never touched. They are therefore carried
   * as raw XML, keyed by the local name of the element, in document order, and
   * written back unchanged.
   */
  preservedElements: Map<string, string[]>;
  /**
   * Namespace declarations the sheet's root carried, by prefix.
   *
   * The same reason as the workbook's: the root is regenerated on save, and a
   * preserved element can use a prefix only the file declared — a form control
   * uses `xdr:`, and without the declaration the written part is not valid XML.
   */
  preservedSheetNamespaces?: Record<string, string>;
  /**
   * Relationships the file declared for this worksheet.
   *
   * A drawing is not referenced from the sheet by name but by relationship id,
   * so copying the drawing part is not enough: without its relationship the
   * sheet points at nothing and every reader ignores the drawing. These are
   * restored so a copied part stays reachable.
   */
  preservedRelationships?: PreservedRelationshipModel[];
  autoFilter?: CellRange;
  /** Tab colour as RGB hex. */
  tabColor?: string;
  defaultColWidth: number;
  defaultRowHeight: number;
  /**
   * Whether the grid is drawn behind the cells.
   *
   * Absent means what the format calls the default, which is to draw it. The
   * three fields below are view settings: they change nothing about what a
   * workbook contains, and everything about how it looks when opened — which is
   * exactly why a save that quietly reset them would be noticed by the person
   * who set them.
   */
  showGridLines?: boolean;
  /** Display zoom in percent; absent means 100. */
  zoomScale?: number;
  /** Whether the sheet runs right to left; absent means left to right. */
  rightToLeft?: boolean;
  /** Whether a cell holding zero shows it; absent means the format's default. */
  showZeros?: boolean;
  /** Whether a cell shows its formula instead of its result; absent means the result. */
  showFormulas?: boolean;
  /** Whether the row and column headers are drawn; absent means they are. */
  showRowColHeaders?: boolean;
  /** Which view the file was last looked at in; absent means the ordinary grid. */
  viewMode?: SheetViewMode;
  /** Zoom of the ordinary grid view in percent; absent means 100. */
  zoomScaleNormal?: number;
  /** Whether every row starts hidden unless it says otherwise; absent means shown. */
  zeroHeight?: boolean;
  /** Number of characters a column of default width holds; absent means the format's default. */
  baseColWidth?: number;
  /** Whether the default row height was set by hand rather than derived. */
  customHeight?: boolean;
  /** Whether the top edge of the sheet carries the thick border. */
  thickTop?: boolean;
  /** Whether the bottom edge of the sheet carries the thick border. */
  thickBottom?: boolean;
  /**
   * Where the cursor sat and what was selected, as the file stated it.
   *
   * Kept as the file wrote it rather than rebuilt from the grid: the position is
   * a matter of where someone was looking, it is stated per pane, and a file that
   * reopens on the cell it was left on is what every other reader expects. The
   * application does not record its own cursor here, which is written down in
   * `docs/COMPATIBILITY.md` rather than left to be discovered.
   */
  selections?: SelectionModel[];
  /**
   * Attributes of `<sheetView>` this model has no name for, kept verbatim.
   *
   * The format has more of them than any application models, and Excel keeps
   * adding them. The ones named above are written from the model; the rest are
   * carried by name and value, because inventing a field per attribute is a race
   * that cannot be won, and dropping them is the silent loss this project exists
   * to avoid.
   */
  preservedViewAttributes?: Map<string, string>;
  /**
   * A split view, which is not a frozen one.
   *
   * A frozen pane keeps rows and columns on screen; a split puts a movable
   * divider where the user dragged it. The format states the second with
   * `state="split"` and a position in twentieths of a point, which this model
   * carries as the file wrote it — no grid shown by this application draws one.
   */
  splitPanes?: SplitPanesModel;
  /**
   * Charts drawn on this sheet.
   *
   * Supported types are editable; unsupported ones keep their DrawingML chart
   * part verbatim and are rewritten byte for byte. Anchors are always modelled
   * so the grid can show every chart as a movable object.
   */
  charts?: ChartModel[];
  /**
   * Pivot tables on this sheet.
   *
   * Editable ones are created or reshaped here and written as real
   * `pivotTable` / `pivotCache` parts. Imported tables that this application
   * does not reshape keep their parts verbatim on the model.
   */
  pivots?: PivotTableModel[];
  /**
   * Structured tables (`ListObject`s) on this sheet.
   *
   * Only tables this application wrote — stamped and re-serializable byte for
   * byte — are lifted here and regenerated on save. Every other table stays in
   * the carried archive parts and is written back unchanged.
   */
  tables?: TableModel[];
  /**
   * Notes (legacy comments) attached to cells of this sheet.
   *
   * Only notes this application wrote — stamped and re-serializable byte for
   * byte, with a drawing that holds nothing but their boxes — are lifted here
   * and regenerated on save. Comments written by Excel or another tool, threaded
   * ones included, stay in the carried parts and are written back unchanged.
   */
  comments?: CommentModel[];
  /**
   * Pictures and shapes placed on this sheet.
   *
   * Charts are modelled apart (`charts`) and share the sheet's drawing part with
   * these on save. Only pictures and shapes this application wrote — stamped
   * and re-serializable byte for byte — are lifted here; whatever Excel or
   * another tool drew (grouped shapes, connectors, SmartArt, form controls,
   * pictures with effects) stays in the carried drawing and its media, unchanged.
   */
  drawings?: DrawingObjectModel[];
  /**
   * How the sheet prints: orientation, paper, scale, margins, headers and footers,
   * manual page breaks.
   *
   * Lifted from `pageSetup`, `pageMargins`, `printOptions`, `headerFooter`,
   * `rowBreaks` and `colBreaks` (and `pageSetUpPr` of `sheetPr`) when the file
   * states them in a form this model can regenerate. The print area and the rows
   * and columns repeated on every page are defined names (`_xlnm.Print_Area`,
   * `_xlnm.Print_Titles`) and stay in {@link WorkbookModel.definedNames}, where
   * `getPrintArea` and `getPrintTitles` read them.
   */
  pageSetup?: PageSetupModel;
  /**
   * Conditional formatting rules authored in CellForge (and stamped round-trip rules).
   * Foreign rules from Excel stay byte-for-byte in {@link SheetModel.preservedElements}.
   */
  conditionalFormats?: ConditionalFormatRuleModel[];
  /**
   * Data validation rules authored in CellForge (and stamped round-trip rules).
   * Foreign rules from Excel stay byte-for-byte in {@link SheetModel.preservedElements}.
   */
  dataValidations?: DataValidationModel[];
  /**
   * In-cell sparklines (`x14:sparklineGroups`) authored in CellForge.
   * Foreign Excel sparklines stay byte-for-byte in {@link SheetModel.preservedElements}.
   */
  sparklines?: SparklineModel[];
  /**
   * Interactive worksheet protection (`<sheetProtection>`) authored in CellForge.
   * Foreign unstamped `<sheetProtection>` stays byte-for-byte in {@link SheetModel.preservedElements}.
   */
  protection?: SheetProtectionModel;
  /**
   * Modern threaded comments (`xl/threadedComments/`) authored in CellForge.
   * Foreign threaded comments stay byte-for-byte in carried archive parts.
   */
  threadedComments?: ThreadedCommentModel[];
  /**
   * Interactive pivot slicers placed on this worksheet.
   */
  slicers?: SlicerModel[];
}

/** Interactive worksheet protection settings (`<sheetProtection>`). */
export interface SheetProtectionModel {
  /** Whether sheet protection is active. */
  sheet: boolean;
  /** Optional Excel legacy 16-bit XOR password hash (4 uppercase hex chars). */
  passwordHash?: string;
  /** Allow formatting cells while protected. */
  allowFormatCells?: boolean;
  /** Allow formatting columns while protected. */
  allowFormatColumns?: boolean;
  /** Allow formatting rows while protected. */
  allowFormatRows?: boolean;
  /** Allow inserting columns while protected. */
  allowInsertColumns?: boolean;
  /** Allow inserting rows while protected. */
  allowInsertRows?: boolean;
  /** Allow deleting columns while protected. */
  allowDeleteColumns?: boolean;
  /** Allow deleting rows while protected. */
  allowDeleteRows?: boolean;
  /** Allow sorting while protected. */
  allowSort?: boolean;
  /** Allow using AutoFilter while protected. */
  allowAutoFilter?: boolean;
  /** Allow using PivotTables while protected. */
  allowPivotTables?: boolean;
  /** Allow editing objects (charts, drawings) while protected. */
  allowObjects?: boolean;
  /** Allow editing scenarios while protected. */
  allowScenarios?: boolean;
}

/** One reply inside a modern threaded comment discussion. */
export interface ThreadedCommentReplyModel {
  id: string;
  author: string;
  text: string;
  /** ISO-8601 UTC timestamp. */
  timestamp: string;
}

/** Modern threaded comment conversation attached to a cell. */
export interface ThreadedCommentModel {
  id: string;
  /** Cell reference in A1 notation (e.g. `B2`). */
  cell: CellKey;
  author: string;
  text: string;
  /** ISO-8601 UTC timestamp. */
  timestamp: string;
  /** Whether the conversation thread is marked resolved. */
  resolved?: boolean;
  replies: ThreadedCommentReplyModel[];
}

/** Placement of an interactive slicer card on a worksheet. */
export interface SlicerAnchorModel {
  col: number;
  row: number;
  widthPx: number;
  heightPx: number;
}

/** Interactive visual filter card linked to a pivot table field. */
export interface SlicerModel {
  id: string;
  name: string;
  /** Target pivot table identifier (`PivotTableModel.id`). */
  pivotId: string;
  /** Source field name filtered by this slicer. */
  field: string;
  /** Allowed display values; absent or empty means all values are active. */
  selectedValues?: string[];
  anchor: SlicerAnchorModel;
  /** Number of button columns inside the slicer card (default `1`). */
  columns?: number;
}

/** Visual kind of an in-cell sparkline. */
export type SparklineType = 'line' | 'column' | 'winLoss';

/** One in-cell sparkline pointing at a numeric series range. */
export interface SparklineModel {
  id: string;
  /** Single A1 destination cell (e.g. `E2`). */
  cell: CellKey;
  /** Source numeric data range (e.g. `A2:D2` or `'Feuille1'!A2:D2`). */
  dataRange: string;
  type: SparklineType;
  /** Main series RGB hex (6 digits, e.g. `0B6E4F`). */
  color?: string;
  /** Negative bar/marker RGB hex (e.g. `D14343`). */
  negativeColor?: string;
  /** Highest value highlight RGB hex. */
  highPointColor?: string;
  /** Lowest value highlight RGB hex. */
  lowPointColor?: string;
  /** Display markers on line sparklines. */
  showMarkers?: boolean;
}

/** Icon set presets supported for conditional formatting `iconSet` rules. */
export type ConditionalFormatIconSet =
  | '3TrafficLights1'
  | '3Arrows'
  | '3Flags'
  | '3Stars'
  | '4Arrows'
  | '5Rating';

/** Rule kinds supported by CellForge conditional formatting. */
export type ConditionalFormatRuleKind =
  | 'cellIs'
  | 'containsText'
  | 'notContainsText'
  | 'beginsWith'
  | 'endsWith'
  | 'duplicateValues'
  | 'uniqueValues'
  | 'top10'
  | 'aboveAverage'
  | 'dataBar'
  | 'colorScale'
  | 'iconSet'
  | 'expression';

/** Comparison operator for `cellIs` conditional formatting rules. */
export type ConditionalFormatOperator =
  | 'greaterThan'
  | 'lessThan'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual'
  | 'equal'
  | 'notEqual'
  | 'between'
  | 'notBetween';

/** Visual differential style applied when a conditional formatting rule matches. */
export interface ConditionalFormatStyleModel {
  /** Solid fill hex (RGB or ARGB, e.g. `D8EFE6`). */
  fillColor?: string;
  /** Font colour hex (RGB or ARGB, e.g. `0B6E4F`). */
  fontColor?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
}

/** One conditional formatting rule on a worksheet. */
export interface ConditionalFormatRuleModel {
  id: string;
  /** Space-separated A1 ranges, e.g. `B2:B20`. */
  sqref: string;
  kind: ConditionalFormatRuleKind;
  priority: number;
  stopIfTrue?: boolean;
  operator?: ConditionalFormatOperator;
  formula1?: string;
  formula2?: string;
  text?: string;
  /** Rank for `top10` rules (default `10`). */
  rank?: number;
  /** Whether `top10` rank is a percentage. */
  percent?: boolean;
  /** Whether `top10` selects bottom values instead of top values. */
  bottom?: boolean;
  /** Whether `aboveAverage` selects above (`true`) or below (`false`). */
  aboveAverage?: boolean;
  style?: ConditionalFormatStyleModel;
  /** Fill colour hex for `dataBar` rules. */
  dataBarColor?: string;
  /** Two or three RGB/ARGB hex colours `[min, mid?, max]` for `colorScale` rules. */
  colorScaleColors?: string[];
  /** Icon set preset for `iconSet` rules. */
  iconSet?: ConditionalFormatIconSet;
  /** Reverse icon order for `iconSet` rules. */
  iconReverse?: boolean;
  /** Show cell value alongside icon for `iconSet` rules (default `true`). */
  iconShowValue?: boolean;
}

/** Validation rule kinds Excel supports. */
export type DataValidationType = 'list' | 'whole' | 'decimal' | 'date' | 'textLength' | 'custom';

/** Comparison operator for numeric, date, and text-length data validations. */
export type DataValidationOperator =
  | 'between'
  | 'notBetween'
  | 'equal'
  | 'notEqual'
  | 'greaterThan'
  | 'lessThan'
  | 'greaterThanOrEqual'
  | 'lessThanOrEqual';

/** One data validation rule on a worksheet. */
export interface DataValidationModel {
  id: string;
  /** Space-separated A1 ranges, e.g. `C2:C50`. */
  sqref: string;
  type: DataValidationType;
  operator?: DataValidationOperator;
  /** Validation formula, e.g. `"Oui,Non"` or `=A1:A5` or `0`. */
  formula1: string;
  /** Upper bound for `between` / `notBetween`. */
  formula2?: string;
  /** Whether empty cells are permitted (default `true`). */
  allowBlank?: boolean;
  /** Show in-cell dropdown for `list` validations (default `true`). */
  showDropDown?: boolean;
  promptTitle?: string;
  prompt?: string;
  errorTitle?: string;
  error?: string;
  errorStyle?: 'stop' | 'warning' | 'information';
}

/** Paper orientation. */
export type PageOrientation = 'portrait' | 'landscape';

/** Page margins in inches, as the file states them. */
export interface PageMarginsModel {
  left: number;
  right: number;
  top: number;
  bottom: number;
  /** Distance from the top edge to the header. */
  header: number;
  /** Distance from the bottom edge to the footer. */
  footer: number;
}

/**
 * Headers and footers, in Excel's code language (`&L`, `&C`, `&R`, `&P`, `&N`,
 * `&D`, `&F`, `&A`…). The text is kept as written: `parseHeaderFooter` and
 * `renderHeaderFooter` read it.
 */
export interface HeaderFooterModel {
  oddHeader?: string;
  oddFooter?: string;
  evenHeader?: string;
  evenFooter?: string;
  firstHeader?: string;
  firstFooter?: string;
  /** Even pages use `evenHeader` / `evenFooter`. */
  differentOddEven?: boolean;
  /** The first page uses `firstHeader` / `firstFooter`. */
  differentFirst?: boolean;
  scaleWithDoc?: boolean;
  alignWithMargins?: boolean;
}

/** Order the pages of a sheet that spans several are numbered in. */
export type PageOrder = 'downThenOver' | 'overThenDown';

/** Page setup of one worksheet. Every field is optional: absent means the file did not state it. */
export interface PageSetupModel {
  orientation?: PageOrientation;
  /** Excel paper size code (`1` Letter, `9` A4, `8` A3, `5` Legal…). */
  paperSize?: number;
  /** Percentage, 10 to 400. Ignored by Excel when `fitToPage` is on. */
  scale?: number;
  /** Fit the print to `fitToWidth` by `fitToHeight` pages (`pageSetUpPr` of `sheetPr`). */
  fitToPage?: boolean;
  /** Pages across; `0` is as many as needed. */
  fitToWidth?: number;
  /** Pages down; `0` is as many as needed. */
  fitToHeight?: number;
  /** Number of the first page. */
  firstPageNumber?: number;
  pageOrder?: PageOrder;
  blackAndWhite?: boolean;
  draft?: boolean;
  margins?: PageMarginsModel;
  /** Print the gridlines (`printOptions gridLines`). */
  printGridlines?: boolean;
  /** Print the row and column headings (`printOptions headings`). */
  printHeadings?: boolean;
  centerHorizontally?: boolean;
  centerVertically?: boolean;
  headerFooter?: HeaderFooterModel;
  /**
   * Manual page breaks before these 0-based rows, ascending: a break before row
   * index 20 starts a page with the 21st row (Excel's `brk id="20"`).
   */
  rowBreaks?: number[];
  /** Manual page breaks before these 0-based columns, ascending. */
  colBreaks?: number[];
  /**
   * `autoPageBreaks="0"` of `pageSetUpPr`: whether Excel shows automatic breaks
   * (`false` hides them).
   */
  autoPageBreaks?: boolean;
  /**
   * Attributes of `<pageSetup>` this model does not interpret (`horizontalDpi`,
   * `verticalDpi`, `copies`, `paperWidth`, and `r:id` of the printer settings),
   * written back as they were. The relationship an `r:id` names is carried with
   * the sheet's other relationships.
   */
  preservedAttributes?: Record<string, string>;
}

/** Raster formats a picture can be embedded in. */
export type DrawingImageFormat = 'png' | 'jpeg' | 'gif' | 'bmp';

/** Preset geometries a shape can take (`prstGeom` of DrawingML). */
export type DrawingShapePreset =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'triangle'
  | 'diamond'
  | 'rightArrow'
  | 'leftArrow'
  | 'upArrow'
  | 'downArrow'
  | 'star5';

/** One picture or shape placed on a sheet. */
export interface DrawingObjectModel {
  /** Stable identity inside the open document. */
  id: string;
  kind: 'image' | 'shape';
  /** Name shown in Excel's selection pane. */
  name: string;
  /** Alternative text. */
  description?: string;
  /** Where the object sits; the same anchoring as a chart. */
  anchor: ChartAnchorModel;
  /** Picture content; present when `kind` is `image`. Treated as immutable. */
  image?: { format: DrawingImageFormat; data: Uint8Array };
  /** Shape appearance; present when `kind` is `shape`. */
  shape?: {
    preset: DrawingShapePreset;
    /** Fill as RGB hex (`4472C4`); absent means no fill. */
    fill?: string;
    /** Outline colour as RGB hex; absent means no outline. */
    line?: string;
    /** Outline width in EMU. */
    lineWidth?: number;
    /** Text inside the shape. Line breaks are `\n`. */
    text?: string;
  };
}

/** One note attached to a cell. */
export interface CommentModel {
  /** Stable identity inside the open document. */
  id: string;
  /** Cell the note is attached to, as an A1 key (`B2`). One note per cell. */
  ref: string;
  /** Who wrote it; absent for an anonymous note. */
  author?: string;
  /** Plain text of the note. Line breaks are `\n`. */
  text: string;
  /** Whether the note stays shown instead of appearing on hover. */
  visible?: boolean;
  /** Width of the note box in points; absent means Excel's default. */
  width?: number;
  /** Height of the note box in points; absent means Excel's default. */
  height?: number;
}

/** Totals-row function of a table column, as `totalsRowFunction` states it. */
export type TableTotalsFunction =
  | 'none'
  | 'sum'
  | 'min'
  | 'max'
  | 'average'
  | 'count'
  | 'countNums'
  | 'stdDev'
  | 'var'
  | 'custom';

/** One column of a structured table. */
export interface TableColumnModel {
  /**
   * Column header. It is also the text of the header cell: Excel repairs a
   * file whose header cells disagree with the column names.
   */
  name: string;
  /** Function the totals row applies to this column; absent means `none`. */
  totalsRowFunction?: TableTotalsFunction;
  /** Text shown in the totals row instead of a function (usually the first column). */
  totalsRowLabel?: string;
  /** Formula of a `custom` totals function, without its leading `=`. */
  totalsRowFormula?: string;
}

/** One structured table on a worksheet. */
export interface TableModel {
  /** Stable identity inside the open document. */
  id: string;
  /** Table name, unique in the workbook; written as `name` and `displayName`. */
  name: string;
  /** Range of the whole table in A1 (`A1:C5`), header and totals rows included. */
  ref: string;
  columns: TableColumnModel[];
  /** Whether the first row is a header row (the default). */
  headerRow: boolean;
  /** Whether the last row is a totals row. */
  totalsRow: boolean;
  /** Built-in or custom table style, for example `TableStyleMedium2`; empty means none. */
  styleName?: string;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  /** Banded rows; absent means the format's default for a new table (shown). */
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
  /** Whether the header row carries filter buttons; absent means it does. */
  autoFilter?: boolean;
}

/**
 * Chart kinds this application can create and edit.
 *
 * `col` is a vertical column / histogram chart (`barChart` with `barDir=col`);
 * `bar` is horizontal. Unsupported kinds from an imported file use
 * {@link ChartModel.rawXml} instead of this discriminant.
 */
export type ChartType =
  | 'col'
  | 'bar'
  | 'line'
  | 'pie'
  | 'doughnut'
  | 'area'
  | 'scatter'
  | 'radar'
  | 'bubble'
  | 'surface';

/**
 * 3D camera of a chart (`<c:view3D>`).
 *
 * Its presence on {@link ChartModel.view3D} is what makes a chart three-dimensional:
 * the writer then emits the `*3DChart` plot element of the kind (`bar3DChart`,
 * `pie3DChart`, `surface3DChart`…). Angles are degrees, as in OOXML.
 */
export interface ChartView3DModel {
  /** Elevation of the camera, -90…90. */
  rotX?: number;
  /** Rotation around the vertical axis, 0…360. */
  rotY?: number;
  /** Height as a percentage of the width (`hPercent`), 5…500. */
  heightPercent?: number;
  /** Depth as a percentage of the width (`depthPercent`), 20…2000. */
  depthPercent?: number;
  /** Right-angle axes (oblique projection) rather than a perspective camera. */
  rightAngleAxes?: boolean;
  /** Perspective field of view, 0…240, when `rightAngleAxes` is off. */
  perspective?: number;
}

/** Where the legend sits relative to the plot. */
export type ChartLegendPosition = 'r' | 'l' | 't' | 'b' | 'tr';

/** One data series inside a chart. */
export interface ChartSeriesModel {
  /** Series title, or a cell reference that holds it. */
  title?: string;
  /** Categories (X labels) as an A1 formula, sheet-qualified when needed. */
  categories?: string;
  /** Values as an A1 formula. */
  values: string;
  /** Scatter / bubble X values; ignored for other chart kinds. */
  xValues?: string;
  /** Bubble sizes as an A1 formula; ignored for other chart kinds. */
  sizes?: string;
  /** Plot this series against the secondary value axis in a combo chart. */
  secondaryAxis?: boolean;
}

/** Cell anchor offset, in English Metric Units (EMU). */
export interface ChartAnchorPoint {
  col: number;
  row: number;
  /** Offset from the left of the cell, in EMU. */
  colOff: number;
  /** Offset from the top of the cell, in EMU. */
  rowOff: number;
}

/**
 * Where a chart sits on the sheet.
 *
 * `twoCell` pins both corners (Excel's usual form when the user resizes);
 * `oneCell` pins the top-left and states a size, which is what openpyxl writes.
 */
export interface ChartAnchorModel {
  kind: 'twoCell' | 'oneCell';
  from: ChartAnchorPoint;
  /** Present for `twoCell` anchors. */
  to?: ChartAnchorPoint;
  /** Extent in EMU, present for `oneCell` anchors. */
  ext?: { cx: number; cy: number };
}

/** Aggregation Excel accepts on a pivot data field. */
export type PivotAggregation =
  | 'sum'
  | 'count'
  | 'average'
  | 'max'
  | 'min'
  | 'product'
  | 'countNums'
  | 'stdDev'
  | 'stdDevp'
  | 'var'
  | 'varp';

/** One data field of a pivot table. */
export interface PivotDataFieldModel {
  /** Source column header. */
  name: string;
  aggregation: PivotAggregation;
  /** Caption shown in the pivot layout; defaults to a localized aggregation label. */
  caption?: string;
}

/** Grouping rule applied to a pivot row field (numeric buckets or date year/month). */
export interface PivotRowGroupingModel {
  /** Row field name to group. */
  field: string;
  kind: 'numberStep' | 'year' | 'month';
  /** Bucket width for `numberStep` (default `10`). */
  step?: number;
}

/** Calculated field evaluated per pivot group (e.g. `[Sales] - [Cost]`). */
export interface PivotCalculatedFieldModel {
  name: string;
  /** Arithmetic expression referencing source fields in brackets (`[FieldA] / [FieldB]`). */
  formula: string;
}

/** One pivot table on a worksheet. */
export interface PivotTableModel {
  /** Stable identity inside the open document. */
  id: string;
  /** Display name written as `name` on `<pivotTableDefinition>`. */
  name: string;
  /** Cache identifier shared with `workbook.xml` `<pivotCache cacheId="…">`. */
  cacheId: number;
  /**
   * Source range in A1, optionally sheet-qualified (`Sheet1!$A$1:$D$20`).
   *
   * The first row is the header row that names the fields.
   */
  sourceRef: string;
  /** Top-left of the pivot layout in A1 on this sheet. */
  location: string;
  rowFields: string[];
  colFields: string[];
  pageFields: string[];
  dataFields: PivotDataFieldModel[];
  /** Optional allowed display values per page/filter field (absent = all values). */
  pageFilterValues?: Record<string, string[]>;
  /** Optional grouping on a row field (numeric bucket or serial date year/month). */
  rowGrouping?: PivotRowGroupingModel;
  /** Optional calculated fields defined on this pivot table. */
  calculatedFields?: PivotCalculatedFieldModel[];
  /**
   * Whether the layout is one this application edits.
   *
   * When false, the OOXML parts on {@link PivotTableModel.rawXml} and the cache
   * companions are written back unchanged.
   */
  editable: boolean;
  /** Pivot table definition kept verbatim for imported tables. */
  rawXml?: string;
  /** Cache definition kept verbatim when present. */
  rawCacheDefinitionXml?: string;
  /** Cache records kept verbatim when present. */
  rawCacheRecordsXml?: string;
}

/** Series stacking mode for column, bar, line, and area charts. */
export type ChartGrouping = 'clustered' | 'stacked' | 'percentStacked';

/** One chart on a worksheet. */
export interface ChartModel {
  /** Stable identity inside the open document. */
  id: string;
  /** Kind when editable; omitted when only {@link ChartModel.rawXml} is known. */
  type?: ChartType;
  /** Stacking mode for `col`, `bar`, `line`, and `area` charts (`clustered` = standard/grouped by default). */
  grouping?: ChartGrouping;
  /** Whether data value labels (`<c:dLbls><c:showVal val="1"/></c:dLbls>`) are displayed. */
  showDataLabels?: boolean;
  /** Whether a linear trendline (`<c:trendline><c:trendlineType val="linear"/></c:trendline>`) is drawn on each series. */
  trendline?: boolean;
  /** Optional secondary plot type for combo charts (e.g. `col` + `line` with secondary Y axis). */
  comboSecondaryType?: 'line' | 'col';
  /** Optional horizontal (category/X) axis title. */
  xAxisTitle?: string;
  /** Optional vertical (value/Y) axis title. */
  yAxisTitle?: string;
  /** Optional minimum bound for the primary value axis. */
  yAxisMin?: number;
  /** Optional maximum bound for the primary value axis. */
  yAxisMax?: number;
  /** Logarithmic (base 10) scale on the primary value axis. */
  yAxisLog?: boolean;
  title?: string;
  showLegend: boolean;
  legendPosition?: ChartLegendPosition;
  series: ChartSeriesModel[];
  anchor: ChartAnchorModel;
  /**
   * 3D camera. Present means the chart is drawn and written as its 3D variant;
   * only meaningful for `col`, `bar`, `line`, `area`, `pie` and `surface`.
   */
  view3D?: ChartView3DModel;
  /** Radar only: fill the polygons (`radarStyle=filled`) instead of drawing lines. */
  radarFilled?: boolean;
  /**
   * Whether the type is one this application edits.
   *
   * When false, {@link ChartModel.rawXml} is the chart part and is written back
   * unchanged — the same fidelity rule as a preserved archive entry.
   */
  editable: boolean;
  /** DrawingML chart part kept verbatim for unsupported kinds. */
  rawXml?: string;
}

/** Where a split view divides a sheet. */
export interface SplitPanesModel {
  /** Horizontal split position, in twentieths of a point, when the sheet states one. */
  x?: number;
  /** Vertical split position, in twentieths of a point, when the sheet states one. */
  y?: number;
  /** Cell the bottom-right pane starts on, in A1 notation. */
  topLeftCell?: string;
  /** Pane that has the focus, such as `bottomRight`. */
  activePane?: string;
}

/** One selection, as `<selection>` states it. */
export interface SelectionModel {
  /** Pane it belongs to, such as `bottomRight`; absent when the sheet has none. */
  pane?: string;
  /** Cell the cursor sits on, in A1 notation. */
  activeCell?: string;
  /** The areas covered, in A1 notation, as the file lists them. */
  sqref?: string;
}

/**
 * The views a worksheet can be saved in.
 *
 * The names are the format's own, minus the ones a spreadsheet cannot show
 * without a printer or a page setup: `pageLayout` and `pageBreakPreview` are the
 * two Excel writes, and anything else is left unstated.
 */
export type SheetViewMode = 'normal' | 'pageBreakPreview' | 'pageLayout';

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

/**
 * A relationship a file declared for a worksheet, as the file stated it.
 *
 * The element is kept verbatim so the target is written back exactly as it was
 * written; `partName` is that target resolved against the package, which is what
 * decides whether the relationship still has something to point at.
 */
export interface PreservedRelationshipModel {
  element: string;
  partName?: string;
  external: boolean;
}

/** A value a query table holds; `null` is an empty cell. */
export type QueryValue = string | number | boolean | null;

/** Where a query reads its data. */
export interface QuerySourceModel {
  /** `file` is read by the host from a path, `web` is fetched over HTTP(S). */
  kind: 'file' | 'web';
  /** A path or `file:///` URL for `file`, an `http(s)://` URL for `web`. */
  location: string;
  /** How the text is parsed. */
  format: 'csv' | 'json' | 'html';
  /** CSV delimiter; detected from the text when omitted. */
  delimiter?: string;
  /**
   * JSON only: where the records are, as a dotted path with optional indices
   * (`data.items`, `results[0].rows`). Omitted, the root is used, or its only array.
   */
  path?: string;
  /** CSV and JSON arrays of arrays: whether the first row names the columns. Default `true`. */
  headers?: boolean;
}

/** Comparison a `filterRows` step applies to one column. */
export type QueryFilterOperator =
  | 'eq'
  | 'ne'
  | 'gt'
  | 'ge'
  | 'lt'
  | 'le'
  | 'contains'
  | 'startsWith'
  | 'endsWith'
  | 'isEmpty'
  | 'notEmpty';

/** One transformation of a query, applied in order to the table the previous step left. */
export type QueryStepModel =
  | { kind: 'selectColumns'; columns: string[] }
  | { kind: 'removeColumns'; columns: string[] }
  | { kind: 'renameColumns'; renames: { from: string; to: string }[] }
  | {
      kind: 'filterRows';
      column: string;
      op: QueryFilterOperator;
      value?: QueryValue;
      /** Text comparisons; default `false`, as an Excel formula compares. */
      caseSensitive?: boolean;
    }
  | { kind: 'sortRows'; column: string; descending?: boolean }
  | { kind: 'keepRows'; count: number }
  | { kind: 'skipRows'; count: number }
  | { kind: 'changeType'; column: string; to: 'number' | 'text' | 'boolean' }
  | { kind: 'removeDuplicates'; columns?: string[] }
  | { kind: 'addColumn'; name: string; expression: string }
  | {
      kind: 'groupBy';
      groupColumns: string[];
      aggregations: Array<{ column: string; op: 'sum' | 'count' | 'avg' | 'min' | 'max'; as: string }>;
    }
  | {
      kind: 'mergeQuery';
      otherQuery: string;
      leftKey: string;
      rightKey: string;
      joinKind: 'left' | 'inner';
      selectColumns?: string[];
    }
  | { kind: 'appendQuery'; otherQuery: string };

/** Where a query's result is written. */
export interface QueryLoadModel {
  /** Name of the destination worksheet; created when missing. */
  sheet: string;
  /** Top-left cell of the result, such as `A1`. Default `A1`. */
  anchor?: string;
  /** Whether the column names are written above the rows. Default `true`. */
  header?: boolean;
}

/** What the last successful refresh wrote, so the next one can clear exactly that. */
export interface QueryLoadedModel {
  sheet: string;
  /** Range written, header included, such as `A1:C10`. */
  range: string;
  /** When it was written, as the host stated it. */
  refreshedAt?: string;
}

/**
 * A saved import: a source, a list of steps and a destination.
 *
 * It is a definition, not data: loading it again re-reads the source. Excel's own
 * Power Query definitions (`DataMashup`, M code) are a different format and stay
 * carried as they are.
 */
export interface QueryModel {
  /** Unique name, compared without regard to case. */
  name: string;
  source: QuerySourceModel;
  steps: QueryStepModel[];
  load: QueryLoadModel;
  loaded?: QueryLoadedModel;
}

/** Value kinds an external link caches: number, string, boolean, error. */
export type ExternalCellType = 'n' | 's' | 'b' | 'e';

/** One cached cell of a linked workbook. */
export interface ExternalCellModel {
  /** Cell address in the linked sheet, such as `B2`. */
  ref: string;
  t: ExternalCellType;
  /** Cached value; an error is its text (`#REF!`), a boolean is `true` or `false`. */
  v: number | string | boolean;
}

/** The cached cells of one sheet of a linked workbook. */
export interface ExternalSheetCacheModel {
  /** Name of the sheet in the linked workbook. */
  sheet: string;
  cells: ExternalCellModel[];
  /** Set when the last refresh of this sheet failed, as the file states it. */
  refreshError?: boolean;
}

/** A name defined in the linked workbook, as `[1]!Name` reaches it. */
export interface ExternalDefinedNameModel {
  name: string;
  refersTo?: string;
  /** Index into {@link ExternalLinkModel.sheetNames} when the name is sheet-scoped. */
  sheetId?: number;
}

/**
 * A link to another workbook (`xl/externalLinks/externalLinkN.xml`).
 *
 * Formulas reach it as `[n]Sheet1!A1`, where `n` is the 1-based position of the
 * link in {@link WorkbookModel.externalLinks}; the values Excel shows without
 * opening the other file are the cached cells held here.
 */
export interface ExternalLinkModel {
  /** Stable identity inside the open document. */
  id: string;
  /** Path or URL of the linked workbook, as the file states it (relative paths stay relative). */
  target: string;
  /** Every sheet name of the linked workbook, in order. */
  sheetNames: string[];
  /** Cached values, by sheet. */
  cache: ExternalSheetCacheModel[];
  definedNames?: ExternalDefinedNameModel[];
  /**
   * The part as the file carried it, written back untouched while the fields
   * above still match `fingerprint`; once they change the part is regenerated.
   */
  source?: { xml: string; rels: string; fingerprint: string };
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
  /**
   * The twelve colours of the file's theme, in the order styles index them
   * (light 1, dark 1, light 2, dark 2, accents 1–6, hyperlink, followed
   * hyperlink), as ARGB hex.
   *
   * Absent when the document has no theme of its own, in which case Office's
   * default palette applies. Used to resolve {@link ThemeColorModel} references.
   */
  themePalette?: string[];
  /**
   * Archive entries this application cannot produce, kept byte for byte.
   *
   * A chart, an image, a pivot cache, or a VBA project is not something the
   * writer knows how to build; regenerating the package without them would turn
   * a rich workbook into a clean and empty one. They are carried as they were
   * read, and copied back unchanged.
   *
   * They live in memory for as long as the document is open, which is the price
   * of fidelity: the writer cannot copy what it was not given.
   */
  preservedParts: Map<string, Uint8Array>;
  /**
   * Content types the file declared, merged into the ones the writer produces.
   *
   * A copied part is only reachable if the package declares its type; Excel
   * refuses a part it cannot type, so this is what makes the copy worth making.
   */
  preservedContentTypes?: string;
  /**
   * `workbook.xml` elements this model does not interpret, kept verbatim.
   *
   * `<pivotCaches>` and `<externalReferences>` name parts that must survive with
   * the file: a cache carried in the package but named by nothing is a cache
   * every reader ignores.
   */
  preservedWorkbookElements: Map<string, string[]>;
  /**
   * Namespace declarations the file's `<workbook>` root carried, by prefix.
   *
   * They are not decoration. A preserved element or attribute can use a prefix
   * the writer knows nothing about — Excel writes `xr2:uid` on `<workbookView>`
   * for its revision tracking — and the declaration lives on the root, which this
   * writer regenerates. Not copying them produced a `xl/workbook.xml` with an
   * **undeclared prefix**: not a loss of detail, an invalid document, which the
   * independent audit found by having openpyxl read what we wrote.
   */
  preservedWorkbookNamespaces?: Record<string, string>;
  /** Relationships the workbook part declared, for the same reason. */
  preservedWorkbookRelationships?: PreservedRelationshipModel[];
  /**
   * Links to other workbooks, in the order `[1]`, `[2]`… name them in formulas.
   *
   * Lifted from the package only when every link is a plain workbook link this
   * application can regenerate; otherwise all of them stay in the carried parts
   * (their order is what the formulas refer to, so they are never split).
   */
  externalLinks?: ExternalLinkModel[];
  /** Saved imports (CSV, JSON, HTML, web) with their transform steps; see {@link QueryModel}. */
  queries?: QueryModel[];
  /** Sandboxed CellForge automation scripts persisted safely in `customXml` (zero VBA). */
  scripts?: AutomationScriptModel[];
}

/** One sandboxed JavaScript automation script attached to a workbook. */
export interface AutomationScriptModel {
  id: string;
  name: string;
  code: string;
  description?: string;
  updatedAt?: string;
}
