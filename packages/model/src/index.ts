/**
 * `@cellforge/model` — the workbook document model.
 *
 * See `docs/ARCHITECTURE.md` for how the model relates to the grid, the engine,
 * and `.xlsx` input/output.
 */

export {
  COLUMN_COUNT,
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  ROW_COUNT,
  columnIndexToName,
  columnNameToIndex,
  forEachCellInRange,
  formatRangeA1,
  normalizeRange,
  parseCellKey,
  parseRange,
  qualifyReference,
  quoteSheetName,
  rangeCellCount,
  rangeContains,
  toCellKey,
  type CellKey,
  type CellRange,
  type CellRef,
} from './address.js';

export {
  DATE_SYSTEM_OFFSET_DAYS,
  dateToSerial,
  isDateFormatCode,
  partsToSerial,
  serialToDate,
  serialToParts,
  type DateParts,
} from './date.js';

export {
  cloneStyle,
  createStyleTable,
  getStyleAt,
  internStyle,
  resolveStyle,
  styleKey,
} from './styles.js';

export {
  DEFAULT_COLUMN_WIDTH,
  DEFAULT_ROW_HEIGHT,
  MAX_SHEET_NAME_LENGTH,
  addSheet,
  applyStyleToRange,
  assertValidSheetName,
  clearRange,
  cloneWorkbook,
  createEmptyWorkbook,
  createSheet,
  deleteCell,
  describeRange,
  getCell,
  getCellAt,
  getCellValue,
  getSheet,
  getUsedRange,
  indexOfSheet,
  isValidSheetName,
  moveSheet,
  nextWorkbookId,
  removeSheet,
  renameSheet,
  setActiveSheet,
  setCell,
  setCellValue,
  setFormula,
  sheetByName,
  uniqueSheetName,
  validateCell,
  writeRows,
} from './workbook.js';

export {
  DEFAULT_CHART_EXTENT,
  EDITABLE_CHART_TYPES,
  addChart,
  cloneChart,
  createChart,
  nextChartId,
  removeChart,
  seriesFromRange,
  updateChart,
} from './charts.js';

export {
  EXCEL_ERROR_VALUES,
  type AlignmentModel,
  type BorderEdgeModel,
  type BordersModel,
  type CellModel,
  type CellStyleModel,
  type CellType,
  type ChartAnchorModel,
  type ChartAnchorPoint,
  type ChartLegendPosition,
  type ChartModel,
  type ChartSeriesModel,
  type ChartType,
  type DateSystem,
  type DefinedNameModel,
  type DocumentPropsModel,
  type ErrorValue,
  type FillModel,
  type FontModel,
  type FrozenPanesModel,
  type HyperlinkModel,
  type PreservedRelationshipModel,
  type SelectionModel,
  type SheetModel,
  type SplitPanesModel,
  type SheetViewMode,
  type SheetVisibility,
  type StyleTableModel,
  type WorkbookModel,
} from './types.js';

export {
  cellDisplayText,
  cellNumericValue,
  inferCellType,
  isErrorValue,
  toCellModel,
} from './values.js';
