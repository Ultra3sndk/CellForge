/**
 * `@cellforge/xlsx-io` — Excel file input, output, and compatibility reporting.
 *
 * The package is isomorphic: it runs in a browser worker and in Node, because it
 * never touches the file system and never imports a Node built-in. A test asserts
 * that property, since it is what lets the same code serve the application and
 * the automated comparison against Excel.
 */

export {
  ArchiveLimitError,
  MAX_COMPRESSED_BYTES,
  MAX_COMPRESSION_RATIO,
  MAX_ENTRY_BYTES,
  MAX_UNCOMPRESSED_BYTES,
  MAX_ZIP_ENTRIES,
  MIN_RATIO_CHECK_BYTES,
  safeUnzip,
  type SafeUnzipOptions,
} from './archive.js';
export {
  inventoryWorkbook,
  lossFeatures,
  reportDegradation,
  type CompatibilityFinding,
  type CompatibilityReport,
  type InventoryOptions,
  type ReportFeature,
} from './report.js';

export { fromFileFormula, toFileFormula } from './formula-names.js';

export { readWorkbook, type ReadWorkbookOptions, type ReadWorkbookResult } from './read.js';

export { writeWorkbook, type WriteWorkbookOptions } from './write.js';

export {
  csvToTable,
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

export { readableArchive } from './library-repairs.js';

export { applyCharts, extractCharts, workbookHasCharts } from './charts.js';

export {
  applyDrawings,
  extractDrawings,
  parseDrawingAnchor,
  serializeDrawingAnchor,
  workbookHasDrawings,
} from './drawings.js';

export { applyPivots, extractPivots, workbookHasPivots } from './pivots.js';

export {
  applyComments,
  extractComments,
  parseCommentsPart,
  parseVml,
  serializeCommentsPart,
  serializeVml,
  workbookHasComments,
} from './comments.js';

export {
  applyExternalLinks,
  extractExternalLinks,
  parseExternalLink,
  serializeExternalLink,
  serializeExternalLinkRelationships,
  workbookHasExternalLinks,
} from './external-links.js';

export {
  refreshExternalLinks,
  resolveExternalTarget,
  type ExternalLinkOutcome,
  type ExternalLinkResolver,
  type ExternalTarget,
  type RefreshExternalLinksOptions,
} from './external-refresh.js';

export { applyTables, extractTables, parseTable, serializeTable, workbookHasTables } from './tables.js';

export {
  applySheetRulesArchive,
  extractSheetRules,
  inspectForeignSheetRules,
  workbookHasSheetRules,
} from './rules.js';
export {
  applySparklinesArchive,
  extractSparklines,
  workbookHasSparklines,
} from './sparklines.js';
export {
  applyRichTextArchive,
  extractRichText,
  workbookHasRichText,
  type RichTextExtractionResult,
} from './rich-text.js';
export {
  SCRIPTS_NAMESPACE,
  applyScripts,
  applyScriptsArchive,
  extractScripts,
  parseScripts,
  serializeScripts,
  workbookHasScripts,
} from './scripts.js';
export {
  EncryptedWorkbookError,
  decryptWorkbookBytes,
  encryptWorkbookBytes,
  isEncryptedWorkbook,
  readCfbStreams,
  writeCfbStreams,
  type EncryptWorkbookOptions,
  type EncryptedWorkbookErrorReason,
} from './encryption.js';
export {
  hashBytes,
  hmacBytes,
  sha1,
  sha256,
  sha384,
  sha512,
  type HashAlgorithmName,
} from './hash.js';
export {
  PROTECTION_EXT_URI,
  applySheetProtectionArchive,
  extractSheetProtection,
  parseSheetProtection,
  serializeSheetProtection,
  workbookHasSheetProtection,
} from './protection.js';
export {
  CT_PERSONS,
  CT_THREADED_COMMENTS,
  NS_THREADED_COMMENTS,
  REL_PERSONS,
  REL_THREADED_COMMENTS,
  applyThreadedCommentsArchive,
  extractThreadedComments,
  parseThreadedCommentsXml,
  serializeThreadedCommentsXml,
  workbookHasThreadedComments,
} from './threaded-comments.js';
export {
  SLICERS_NAMESPACE,
  applySlicersArchive,
  extractSlicers,
  parseSlicers,
  serializeSlicers,
  workbookHasSlicers,
} from './slicers.js';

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

export {
  QUERIES_NAMESPACE,
  applyQueries,
  extractQueries,
  parseQueries,
  serializeQueries,
  workbookHasQueries,
} from './queries.js';

export {
  DEFAULT_MAX_WEB_CHARACTERS,
  DEFAULT_WEB_TIMEOUT_MS,
  createWebFetcher,
  htmlToTable,
  jsonToTable,
  parseSourceText,
  querySourceFor,
  refreshQueries,
  refreshQuery,
  runQuery,
  type QueryHost,
  type QueryRefreshResult,
  type WebFetcherOptions,
} from './query-source.js';

export {
  PAGE_ELEMENTS,
  liftPageSetup,
  pageSetupFragments,
  splitPageSetUpPr,
  withPageSetUpPr,
  type SheetPrFlags,
} from './page-setup.js';

export {
  PdfExportError,
  decodePngForPdf,
  workbookToPdf,
  type PdfExport,
  type PdfExportOptions,
} from './pdf.js';
