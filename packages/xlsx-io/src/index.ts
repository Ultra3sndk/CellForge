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
  lossFeatures,
  reportDegradation,
  type CompatibilityFinding,
  type CompatibilityReport,
  type InventoryOptions,
  type ReportFeature,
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
  structurePlan,
  mergeRawParts,
  needsStyleExtras,
  patchWorkbookArchive,
  preservedPlan,
  preservedStylesPlan,
  relationshipsPlan,
  sheetPartPaths,
  styleExtrasPlan,
  tabColorPlan,
  workbookPartsPlan,
  type ArchivePatches,
  type ColumnOutline,
  type FontDecorations,
  type PreservedParts,
  type RawArchiveFindings,
  type RestoredRelationship,
  type SheetDecorations,
  type SheetStructure,
  type SheetRelationships,
  type SheetStyleExtras,
  type StyleExtras,
  type WorkbookDecorations,
  type WorkbookStructure,
  type WorkbookParts,
  type WorkbookPreserved,
  type WorkbookPreservedStyles,
  type WorkbookRelationships,
  type WorkbookStyleExtras,
  type WorkbookTabColors,
} from './ooxml.js';

export type {
  XlsxCell,
  XlsxCellStyle,
  XlsxRange,
  XlsxWorksheet,
  XlsxWorkbook,
} from './xlsx-types.js';
