/**
 * `@cellforge/grid-ui` — the spreadsheet surface.
 *
 * Exposes the shell and the grid handle; nothing else in the application needs
 * to know that the grid is currently rendered by Univer.
 */

export { AppShell, type AppShellProps, type ForgeThemeMode, type UpdateBadgeInfo } from './AppShell.js';
export {
  CommandPalette,
  ShortcutsDialog,
  type CommandPaletteProps,
  type PaletteCommand,
  type ShortcutGroup,
  type ShortcutsDialogProps,
} from './CommandPalette.js';
export {
  GoalSeekDialog,
  SolverDialog,
  type GoalSeekDialogDraft,
  type GoalSeekDialogOutcome,
  type GoalSeekDialogProps,
  type SolverConstraintDraft,
  type SolverDialogDraft,
  type SolverDialogOutcome,
  type SolverDialogProps,
} from './AnalysisDialogs.js';
export { ChartDialog, type ChartDialogDraft, type ChartDialogProps } from './ChartDialog.js';
export { ChartLayer, type ChartLayerProps } from './ChartLayer.js';
export { AuditLayer, type AuditArrow, type AuditLayerProps } from './AuditLayer.js';
export {
  FormulaAuditDialog,
  RichTextDialog,
  ScriptsDialog,
  type FormulaAuditDialogProps,
  type FormulaAuditRefView,
  type FormulaAuditSnapshot,
  type FormulaAuditStepView,
  type RichTextDialogProps,
  type ScriptExecutionOutcome,
  type ScriptsDialogProps,
} from './Palier3Dialogs.js';
export { DrawingLayer, type DrawingLayerProps } from './DrawingLayer.js';
export { CommentsSparklinesLayer, type CommentsSparklinesLayerProps } from './CommentsSparklinesLayer.js';
export { SlicerLayer, type SlicerLayerProps } from './SlicerLayer.js';
export {
  PasswordDialog,
  SheetProtectionDialog,
  SlicerDialog,
  ThreadedCommentsDialog,
  type PasswordDialogProps,
  type SheetProtectionDialogProps,
  type SlicerDialogProps,
  type ThreadedCommentsDialogProps,
} from './Palier4Dialogs.js';
export { PivotSidePanel, type PivotSidePanelProps } from './PivotSidePanel.js';
export { SparklineDialog, type SparklineDialogProps } from './SparklineDialog.js';
export { SheetRulesLayer, type SheetRulesLayerProps } from './SheetRulesLayer.js';
export {
  ConditionalFormatDialog,
  DataToolsDialog,
  DataValidationDialog,
  HyperlinkDialog,
  NameManagerDialog,
  PasteSpecialDialog,
  SortFilterDialog,
  type ConditionalFormatDialogProps,
  type DataToolsDialogProps,
  type DataValidationDialogProps,
  type HyperlinkDialogProps,
  type NameManagerDialogProps,
  type PasteSpecialDialogProps,
  type SortFilterDialogProps,
} from './Palier1Dialogs.js';
export {
  ExternalLinksDialog,
  QueriesDialog,
  type ExternalLinksDialogProps,
  type PickedDataFile,
  type QueriesDialogProps,
} from './DataDialogs.js';
export { PageSetupPdfDialog, type PageSetupPdfDialogProps } from './PageSetupPdfDialog.js';
export {
  CommentDialog,
  DrawingDialog,
  PivotDialog,
  TableDialog,
  type CommentDialogProps,
  type DrawingDialogProps,
  type PickedImageFile,
  type PivotDialogProps,
  type TableDialogProps,
} from './SheetObjectsDialogs.js';
export { editsDocument } from './commands.js';
export { CellForgeGrid, type CellForgeGridProps, type GridHandle, type SelectionSummary } from './CellForgeGrid.js';
export { copyFor, localeFromLanguages, type GridCopy, type GridLocale } from './i18n.js';
export {
  differences,
  digestOf,
  digestSheet,
  short,
  type Digest,
  type DigestEntry,
} from './model-digest.js';
export {
  displayTextOf,
  findAll,
  findNext,
  replaceAllInWorkbook,
  replaceMatchInWorkbook,
  type FindMatch,
  type FindOptions,
  type FindPosition,
  type FindResult,
} from './search.js';
export {
  charactersToPixels,
  pixelsToCharacters,
  pixelsToPoints,
  pointsToPixels,
  roundingFor,
  SIZE_ROUNDING_CHARACTERS,
  SIZE_ROUNDING_POINTS,
  withinRounding,
  type SizeUnit,
} from './sizes.js';
export {
  argbToHex,
  fromUniverWorkbook,
  hexToArgb,
  toUniverWorkbook,
} from './univer-adapter.js';
