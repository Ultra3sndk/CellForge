/**
 * `@cellforge/xlsx-io` — Excel file input, output, and compatibility reporting.
 *
 * The package is isomorphic: it runs in a browser worker and in Node, because it
 * never touches the file system and never imports a Node built-in. A test asserts
 * that property, since it is what lets the same code serve the application and
 * the automated comparison against Excel.
 */

export {
  inventoryWorkbook,
  reportDegradation,
  summarizeLosses,
  type CompatibilityFinding,
  type CompatibilityReport,
  type InventoryOptions,
} from './report.js';

export { readWorkbook, type ReadWorkbookOptions, type ReadWorkbookResult } from './read.js';

export { writeWorkbook, type WriteWorkbookOptions } from './write.js';

export {
  csvToWorkbook,
  detectDelimiter,
  parseCsv,
  serializeCsv,
  sheetNameFrom,
  workbookToCsv,
  type CsvDialect,
  type CsvExport,
  type ReadCsvOptions,
} from './csv.js';

export {
  decorationPlan,
  mergeFontDecorations,
  patchWorkbookArchive,
  readFontDecorations,
  type ArchivePatches,
  type FontDecorations,
  type SheetDecorations,
  type WorkbookDecorations,
} from './ooxml.js';

export type {
  XlsxCell,
  XlsxCellStyle,
  XlsxRange,
  XlsxWorksheet,
  XlsxWorkbook,
} from './xlsx-types.js';
