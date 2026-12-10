/**
 * Application wiring.
 *
 * Connects the preload bridge, the document model, and the grid: open, edit,
 * save, and the menu commands in between. All file access is delegated to the
 * main process; this module never touches the file system.
 */

import {
  addSheet,
  applyFlashFill,
  cloneWorkbook,
  createEmptyWorkbook,
  freezeFirstColumn,
  freezePanesAt,
  freezeTopRow,
  internStyle,
  isAllowedHyperlinkTarget,
  parseCellKey,
  parseRange,
  setCellValue,
  setFormula,
  setPageSetup,
  unfreezePanes,
  type PageSetupModel,
  type WorkbookModel,
} from '@cellforge/model';
import {
  auditCellFormula,
  createSolverReportSheet,
  loadSolverModelFromWorkbook,
  runWorkbookScript,
  saveSolverModelToWorkbook,
  type SolverOutcome,
} from '@cellforge/engine';
import {
  AppShell,
  CommentDialog,
  ConditionalFormatDialog,
  DataToolsDialog,
  DataValidationDialog,
  DrawingDialog,
  ExternalLinksDialog,
  FormulaAuditDialog,
  GoalSeekDialog,
  HyperlinkDialog,
  NameManagerDialog,
  PageSetupPdfDialog,
  PasswordDialog,
  PasteSpecialDialog,
  PivotDialog,
  PivotSidePanel,
  QueriesDialog,
  RichTextDialog,
  ScriptsDialog,
  SheetProtectionDialog,
  SlicerDialog,
  SolverDialog,
  SortFilterDialog,
  SparklineDialog,
  TableDialog,
  ThreadedCommentsDialog,
  copyFor,
  differences,
  digestOf,
  localeFromLanguages,
  type AuditArrow,
  type FindPosition,
  type FormulaAuditSnapshot,
  type GoalSeekDialogDraft,
  type GridHandle,
  type PaletteCommand,
  type SolverDialogDraft,
  type UpdateBadgeInfo,
} from '@cellforge/grid-ui';

import { appCopyFor } from './app-copy.js';
import {
  holdsMacros,
  overwritesInPlace,
  suggestedCsvName,
  suggestedPdfName,
  suggestedWorkbookName,
} from './save-path.js';
import {
  EncryptedWorkbookError,
  lossFeatures,
  refreshExternalLinks,
  refreshQueries,
  refreshQuery,
  sheetNameFrom,
  type CompatibilityReport,
  type QueryHost,
  type ReportFeature,
} from '@cellforge/xlsx-io';
import {
  csvToWorkbookOffThread,
  disposeIoWorker,
  goalSeekOffThread,
  readWorkbookOffThread,
  solveWorkbookOffThread,
  workbookToCsvOffThread,
  workbookToPdfOffThread,
  writeWorkbookOffThread,
} from './io-worker-client.js';
import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import type { CellForgeBridge, CommandMessage, OpenedFile, UpdateStatus } from '../shared/ipc.cjs';

/**
 * Version stamped on documents the application creates.
 *
 * Replaced at build time by the version in the manifest the installer was built
 * from; stating it here as well would be a second place to change, and the two
 * would drift.
 */
const APP_VERSION = __CELLFORGE_VERSION__;

/**
 * How often a modified document is copied to the recovery journal.
 *
 * Frequent enough that a crash costs seconds of work, rare enough that writing a
 * whole workbook does not compete with the editing it protects.
 */
const AUTOSAVE_INTERVAL_MS = 20_000;

/** How long a smoke check waits for the interface to report a state change. */
const CHECK_TIMEOUT_MS = 5_000;

/** How long a smoke check lets the grid settle after loading a document. */
const CHECK_SETTLE_MS = 100;

/**
 * How long a formula is given to be computed.
 *
 * The calculation is asynchronous: a value typed here is absent for a moment and
 * arrives on its own. Measured on this machine, a trivial sum takes under three
 * seconds, and the wait is generous on purpose — a check that is flaky is a check
 * nobody reads.
 */
const CHECK_FORMULA_TIMEOUT_MS = 10_000;

/**
 * Stand-in used when the page runs outside Electron, such as the bundler's own
 * development server. It keeps the interface renderable and makes the missing
 * capability visible instead of silent.
 */
const DETACHED_BRIDGE: CellForgeBridge = {
  // The window says why nothing can be opened, in the language it is read in; this
  // only keeps the shape of the bridge so that the interface stays renderable. It
  // used to raise a French `window.alert`, which was both uninterruptible and
  // untranslated.
  openFile: async () => null,
  openPath: async (path) => {
    throw new Error(`Cannot open ${path} outside the desktop application`);
  },
  saveFile: async () => ({ canceled: true }),
  importCsv: async () => null,
  exportCsv: async () => ({ canceled: true }),
  exportPdf: async () => ({ canceled: true }),
  printPage: async () => undefined,
  pickImage: async () => null,
  pickDataFile: async () => null,
  readDataFile: async (path) => {
    throw new Error(`Cannot read ${path} outside the desktop application`);
  },
  pickWorkbookBytes: async () => null,
  fetchQueryUrl: async (url) => {
    throw new Error(`Cannot fetch ${url} outside the desktop application`);
  },
  recentFiles: async () => [],
  autosave: async () => undefined,
  recoverDocument: async () => null,
  discardRecovery: async () => undefined,
  confirmDiscard: async () => 'cancel',
  setDocumentState: () => undefined,
  closeWindow: () => undefined,
  getUpdateStatus: async () => ({ state: 'idle', currentVersion: APP_VERSION }),
  checkUpdates: async () => ({ state: 'idle', currentVersion: APP_VERSION }),
  installUpdate: async () => ({ ok: false }),
  onUpdateStatus: () => () => undefined,
  onCommand: () => () => undefined,
  onOpenRequested: () => () => undefined,
};

/**
 * Resolves the preload bridge, warning once when it is missing.
 *
 * @returns The bridge, or a stand-in that reports the missing capability.
 */
function useBridge(): CellForgeBridge {
  return useMemo(() => {
    if (window.cellforge === undefined) {
      console.warn('Preload bridge unavailable: file operations are disabled');
      return DETACHED_BRIDGE;
    }
    return window.cellforge;
  }, []);
}

/** Renders the application. */
export function App(): ReactElement {
  const bridge = useBridge();
  const locale = useMemo(() => localeFromLanguages(navigator.languages ?? [navigator.language]), []);
  const copy = useMemo(() => copyFor(locale), [locale]);
  const appCopy = useMemo(() => appCopyFor(locale), [locale]);
  /**
   * Losses the document carries because of the file it came from.
   *
   * The write report describes a save, and a save cannot mention what the model
   * never held — a default format for a row or a column is such a thing. What the
   * file said when it was read is therefore remembered for as long as it is open,
   * so that the warning does not vanish the moment the loss becomes real.
   */
  const documentLossesRef = useRef<ReportFeature[]>([]);

  const showLosses = useCallback(
    (report: CompatibilityReport | undefined, replacesTheDocument: boolean): void => {
      const features = report === undefined ? [] : lossFeatures(report);
      if (replacesTheDocument) documentLossesRef.current = features;
      const shown = [...new Set([...documentLossesRef.current, ...features])];
      setWarning(shown.map((feature) => appCopy.reportLosses[feature]));
    },
    [appCopy],
  );

  const [documentPath, setDocumentPath] = useState<string | undefined>(undefined);
  const [dirty, setDirty] = useState(false);
  const [warning, setWarning] = useState<string[]>([]);
  const [notice, setNotice] = useState<string | undefined>(undefined);
  const [activeDialog, setActiveDialog] = useState<
    | { kind: 'page-setup-pdf'; workbook: WorkbookModel; sheetIndex: number }
    | { kind: 'goal-seek'; initialCell: string }
    | { kind: 'solver'; initialCell: string }
    | { kind: 'table'; workbook: WorkbookModel; sheetIndex: number; initialRange: string }
    | { kind: 'comment'; workbook: WorkbookModel; sheetIndex: number; initialCell: string }
    | { kind: 'drawing'; workbook: WorkbookModel; sheetIndex: number; initialCell: string }
    | { kind: 'pivot'; workbook: WorkbookModel; sheetIndex: number; initialRange: string }
    | { kind: 'queries'; workbook: WorkbookModel }
    | { kind: 'external-links'; workbook: WorkbookModel }
    | { kind: 'sort-filter'; workbook: WorkbookModel; sheetIndex: number; initialRange: string }
    | { kind: 'conditional-format'; workbook: WorkbookModel; sheetIndex: number; initialRange: string }
    | { kind: 'data-validation'; workbook: WorkbookModel; sheetIndex: number; initialRange: string }
    | { kind: 'name-manager'; workbook: WorkbookModel; sheetIndex: number; initialRange: string }
    | { kind: 'hyperlink'; workbook: WorkbookModel; sheetIndex: number; initialCell: string }
    | { kind: 'paste-special'; workbook: WorkbookModel; sheetIndex: number; initialSource: string; initialTarget: string }
    | { kind: 'data-tools'; workbook: WorkbookModel; sheetIndex: number; initialRange: string; tab: 'duplicates' | 'textToCols' }
    | { kind: 'sparkline'; workbook: WorkbookModel; sheetIndex: number; initialCell: string; initialRange: string }
    | { kind: 'formula-audit'; audit: FormulaAuditSnapshot; showFormulas: boolean }
    | { kind: 'rich-text'; workbook: WorkbookModel; sheetIndex: number; cellKey: string }
    | { kind: 'scripts'; workbook: WorkbookModel }
    | { kind: 'protect-sheet'; workbook: WorkbookModel; sheetIndex: number; selectionRange: string }
    | { kind: 'slicer'; workbook: WorkbookModel; sheetIndex: number }
    | { kind: 'threaded-comments'; workbook: WorkbookModel; sheetIndex: number; initialCell: string }
    | { kind: 'password-open'; file: OpenedFile; errorMessage?: string }
    | { kind: 'password-save' }
    | undefined
  >(undefined);
  const [pivotPanelWorkbook, setPivotPanelWorkbook] = useState<{ workbook: WorkbookModel; sheetIndex: number } | undefined>(
    undefined,
  );
  const [auditArrows, setAuditArrows] = useState<AuditArrow[]>([]);
  const lastSolverOutcomeRef = useRef<SolverOutcome | undefined>(undefined);

  const handleRef = useRef<GridHandle | undefined>(undefined);
  const dirtyRef = useRef(false);
  const savingRef = useRef(false);
  const closingRef = useRef(false);
  const autosavingRef = useRef(false);
  const editVersionRef = useRef(0);
  const recoveryEpochRef = useRef(0);
  const documentReplacedRef = useRef(false);
  const pendingLoadRef = useRef<{ model: WorkbookModel; dirty: boolean } | undefined>(undefined);
  const recoveryRanRef = useRef(false);
  // Only the smoke check changes this; a person gets the twenty seconds below.
  const [autosaveIntervalMs, setAutosaveIntervalMs] = useState(AUTOSAVE_INTERVAL_MS);
  // Incremented by the menu's search, palette, and shortcuts commands; the shell
  // turns them into focused overlays, which is a matter of chrome rather than documents.
  const [findRequest, setFindRequest] = useState(0);
  const [replaceRequest, setReplaceRequest] = useState(0);
  const [paletteRequest, setPaletteRequest] = useState(0);
  const [shortcutsRequest, setShortcutsRequest] = useState(0);
  const pathRef = useRef<string | undefined>(undefined);

  const documentName = documentPath === undefined ? copy.untitled : baseName(documentPath);

  // Keep `<html lang="...">` synchronized with the active interface locale.
  useEffect(() => {
    document.documentElement.lang = locale;
  }, [locale]);

  // The window title and the macOS close proxy follow the reported state.
  useEffect(() => {
    bridge.setDocumentState({ ...(documentPath === undefined ? {} : { path: documentPath }), dirty });
  }, [bridge, documentPath, dirty]);

  // A recovery copy exists for unsaved work only: once the bytes are on disk, or
  // once the user has chosen to lose them, it has no reason to stay.
  const discardRecovery = useCallback(async () => {
    recoveryEpochRef.current += 1;
    try {
      await bridge.discardRecovery();
    } catch {
      // A journal that cannot be removed must not interrupt anything.
    }
  }, [bridge]);

  const applyModel = useCallback(
    (model: WorkbookModel, report: CompatibilityReport | undefined, path: string | undefined) => {
      documentReplacedRef.current = true;
      if (handleRef.current !== undefined) {
        pendingLoadRef.current = undefined;
        handleRef.current.loadWorkbook(model);
      } else {
        pendingLoadRef.current = { model, dirty: false };
      }
      pathRef.current = path;
      setDocumentPath(path);
      dirtyRef.current = false;
      setDirty(false);
      // The report names features; the sentences belong to the interface, in the
      // language this window is read in.
      showLosses(report, true);
      setNotice(undefined);
    },
    [showLosses],
  );

  const loadFile = useCallback(
    async (file: OpenedFile, password?: string) => {
      try {
        const { model, report } = await readWorkbookOffThread(file.bytes, {
          id: `workbook-${file.path}`,
          ...(password === undefined ? {} : { password }),
        });
        setActiveDialog((curr) => (curr?.kind === 'password-open' ? undefined : curr));
        applyModel(model, report, file.path);
        await discardRecovery();
      } catch (error) {
        if (error instanceof EncryptedWorkbookError && (error.reason === 'passwordRequired' || error.reason === 'invalidPassword')) {
          setActiveDialog({
            kind: 'password-open',
            file,
            ...(error.reason === 'invalidPassword' ? { errorMessage: copy.passwordInvalidNotice } : {}),
          });
          return;
        }
        throw error;
      }
    },
    [applyModel, copy.passwordInvalidNotice, discardRecovery],
  );

  const saveEncrypted = useCallback(
    async (password: string): Promise<boolean> => {
      if (window.cellforge === undefined) {
        setNotice(appCopy.noFileAccess);
        return false;
      }
      if (savingRef.current) return false;
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return false;
      savingRef.current = true;
      const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
      try {
        const bytes = await writeWorkbookOffThread(model, { report, password });
        const result = await bridge.saveFile({
          suggestedName: suggestedWorkbookName(documentName),
          bytes,
        });
        if (result.canceled || result.path === undefined) return false;
        pathRef.current = result.path;
        setDocumentPath(result.path);
        showLosses(report, false);
        handleRef.current?.markSaved();
        dirtyRef.current = false;
        setDirty(false);
        await discardRecovery();
        setNotice(appCopy.encryptedSavedNotice(baseName(result.path)));
        return true;
      } catch (error) {
        setNotice(`${copy.saveFailed} : ${messageOf(error)}`);
        return false;
      } finally {
        savingRef.current = false;
      }
    },
    [appCopy, bridge, copy.saveFailed, discardRecovery, documentName, showLosses],
  );

  const save = useCallback(
    async (saveAs: boolean): Promise<boolean> => {
      if (window.cellforge === undefined) {
        setNotice(appCopy.noFileAccess);
        return false;
      }
      if (savingRef.current) return false;
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return false;
      savingRef.current = true;
      const versionAtStart = editVersionRef.current;
      const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
      const opened = pathRef.current;
      try {
        const bytes = await writeWorkbookOffThread(model, { report });
        // A macro workbook is never written over: this writer produces a plain
        // `.xlsx`, so saving in place would destroy the macros and tell the user
        // afterwards. The save becomes a copy under a name that says what it is.
        const keepsOriginal = holdsMacros(opened);
        const result = await bridge.saveFile({
          ...(overwritesInPlace(opened, saveAs) ? { path: opened } : {}),
          suggestedName: suggestedWorkbookName(documentName),
          bytes,
        });
        if (result.canceled || result.path === undefined) return false;
        pathRef.current = result.path;
        setDocumentPath(result.path);
        // What the writer could not keep, added to what the document already
        // carried when it was opened.
        showLosses(report, false);
        setNotice(keepsOriginal ? appCopy.macroWorkbookKept : undefined);
        // Only clear the dirty flag and recovery copy if no edit occurred while
        // the save was in flight.
        if (editVersionRef.current === versionAtStart) {
          handleRef.current?.markSaved();
          dirtyRef.current = false;
          setDirty(false);
          await discardRecovery();
        }
        return true;
      } catch (error) {
        setNotice(`${copy.saveFailed} : ${messageOf(error)}`);
        return false;
      } finally {
        savingRef.current = false;
      }
    },
    [appCopy.macroWorkbookKept, appCopy.noFileAccess, bridge, copy.saveFailed, discardRecovery, documentName, showLosses],
  );

  /**
   * Asks what to do about unsaved changes before the document is replaced.
   *
   * Deliberately leaves `dirtyRef` and any recovery copy untouched when the user
   * chooses to discard: callers may still cancel a file dialog or fail to read
   * the next file, in which case the current unsaved document stays open and
   * must keep its dirty state and recovery copy.
   *
   * @returns `true` when the caller may go on, `false` when the user cancelled
   *   or when saving failed.
   */
  const confirmLosingChanges = useCallback(async (): Promise<boolean> => {
    if (!dirtyRef.current) return true;
    const choice = await bridge.confirmDiscard(documentName);
    if (choice === 'cancel') return false;
    if (choice === 'save') return await save(false);
    return true;
  }, [bridge, documentName, save]);

  const openByPath = useCallback(
    async (path: string) => {
      if (!(await confirmLosingChanges())) return;
      try {
        await loadFile(await bridge.openPath(path));
      } catch (error) {
        setNotice(`${copy.openFailed} : ${messageOf(error)}`);
      }
    },
    [bridge, confirmLosingChanges, copy.openFailed, loadFile],
  );

  const closeRequested = useCallback(async () => {
    if (closingRef.current) return;
    closingRef.current = true;
    try {
      if (!(await confirmLosingChanges())) return;
      await discardRecovery();
      dirtyRef.current = false;
      bridge.closeWindow();
    } finally {
      closingRef.current = false;
    }
  }, [bridge, confirmLosingChanges, discardRecovery]);

  const newWorkbook = useCallback(async () => {
    // Creating a document replaces the one being edited, so it asks the same
    // question that opening one does.
    if (!(await confirmLosingChanges())) return;
    applyModel(createEmptyWorkbook({ firstSheetName: copy.defaultSheetName }), undefined, undefined);
    await discardRecovery();
  }, [applyModel, confirmLosingChanges, copy.defaultSheetName, discardRecovery]);

  const open = useCallback(async () => {
    if (window.cellforge === undefined) {
      setNotice(appCopy.noFileAccess);
      return;
    }
    if (!(await confirmLosingChanges())) return;
    try {
      const file = await bridge.openFile();
      if (file !== null) await loadFile(file);
    } catch (error) {
      setNotice(`${copy.openFailed} : ${messageOf(error)}`);
    }
  }, [appCopy.noFileAccess, bridge, confirmLosingChanges, copy.openFailed, loadFile]);

  const importCsv = useCallback(async () => {
    if (window.cellforge === undefined) {
      setNotice(appCopy.noFileAccess);
      return;
    }
    if (!(await confirmLosingChanges())) return;
    try {
      const file = await bridge.importCsv();
      if (file === null) return;
      const model = await csvToWorkbookOffThread(file.text, {
        sheetName: sheetNameFrom(baseName(file.name).replace(/\.(csv|txt|tsv)$/i, '')),
        id: `workbook-${file.path}`,
      });
      // A CSV is not a workbook: the document stays untitled until it is saved
      // as one, so the import can never overwrite the file it came from.
      applyModel(model, undefined, undefined);
      await discardRecovery();
      setNotice(appCopy.csvImportedNotice(file.name, model.sheets[0]?.cells.size ?? 0));
    } catch (error) {
      setNotice(`${copy.csvImportFailed} : ${messageOf(error)}`);
    }
  }, [appCopy, applyModel, bridge, confirmLosingChanges, copy.csvImportFailed, discardRecovery]);

  const exportCsv = useCallback(async () => {
    if (window.cellforge === undefined) {
      setNotice(appCopy.noFileAccess);
      return;
    }
    const model = handleRef.current?.readWorkbook();
    if (model === undefined) return;
    try {
      const exported = await workbookToCsvOffThread(model);
      if (exported.text === '') {
        setNotice(copy.csvEmptySheet);
        return;
      }
      const result = await bridge.exportCsv({
        suggestedName: suggestedCsvName(documentName),
        text: exported.text,
      });
      if (result.canceled || result.path === undefined) return;
      const loss = exported.unresolved.length === 0 ? '' : ` — ${copy.csvUnresolved} : ${exported.unresolved.join(', ')}`;
      setNotice(`${copy.csvExported} ${baseName(result.path)}${loss}`);
    } catch (error) {
      setNotice(`${copy.csvExportFailed} : ${messageOf(error)}`);
    }
  }, [appCopy.noFileAccess, bridge, copy, documentName]);

  // The recovery copy is written from here because the renderer owns the
  // document: the main process can only store bytes it is handed. The name comes
  // from the path ref rather than from state, so renaming the document does not
  // disturb the writer.
  const saveRecoveryCopy = useCallback(async (): Promise<void> => {
    if (savingRef.current || autosavingRef.current || !dirtyRef.current) return;
    const model = handleRef.current?.readWorkbook();
    if (model === undefined) return;
    autosavingRef.current = true;
    const epoch = recoveryEpochRef.current;
    const path = pathRef.current;
    const name = path === undefined ? copy.untitled : baseName(path);
    try {
      const bytes = await writeWorkbookOffThread(model);
      if (savingRef.current || !dirtyRef.current || recoveryEpochRef.current !== epoch) return;
      await bridge.autosave({ ...(path === undefined ? {} : { documentPath: path }), name, bytes });
      // If a save or document switch discarded recovery while the IPC was in
      // flight, clean up the stale copy we just wrote.
      if (recoveryEpochRef.current !== epoch) await discardRecovery();
    } catch {
      // A copy that cannot be written must not interrupt the editing it exists
      // to protect: the user finds out when the application closes, not now.
    } finally {
      autosavingRef.current = false;
    }
  }, [bridge, copy.untitled, discardRecovery]);

  // The round-trip smoke test drives the whole file path from here: the renderer
  // owns the writer, the bridge owns the disk, and the check reports through the
  // console, which the main process records. Nothing else calls it.
  const checkRoundTrip = useCallback(
    async (path: string | undefined) => {
      if (path === undefined) return;
      try {
        const workbook = createEmptyWorkbook({ firstSheetName: 'Aller-retour' });
        const sheet = workbook.sheets[0]!;
        setCellValue(sheet, 'A1', 'aller-retour');
        setCellValue(sheet, 'A2', 1250.5);
        // View settings travel with the document too, and a save that reset them
        // would be as visible to the person who set them as a lost value.
        sheet.showGridLines = false;
        sheet.zoomScale = 150;
        sheet.rightToLeft = true;
        sheet.showZeros = false;
        sheet.viewMode = 'pageLayout';
        // An attribute the model has no name for: the round trip has to carry it
        // as a name and a value rather than as a field.
        sheet.preservedViewAttributes = new Map([['showRuler', '0']]);
        sheet.selections = [{ pane: 'bottomRight', activeCell: 'C7', sqref: 'C7 D9:E11' }];
        const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
        const bytes = await writeWorkbookOffThread(workbook, { report });

        const saved = await bridge.saveFile({ path, suggestedName: 'aller-retour.xlsx', bytes });
        if (saved.canceled || saved.path === undefined) throw new Error('the save was cancelled');

        const file = await bridge.openPath(saved.path);
        const { model } = await readWorkbookOffThread(file.bytes);
        const back = model.sheets[0]!;
        const intact =
          back.cells.get('A1')?.v === 'aller-retour' &&
          back.cells.get('A2')?.v === 1250.5 &&
          back.showGridLines === false &&
          back.zoomScale === 150 &&
          back.rightToLeft === true &&
          back.showZeros === false &&
          back.viewMode === 'pageLayout' &&
          back.preservedViewAttributes?.get('showRuler') === '0' &&
          back.selections?.[0]?.activeCell === 'C7' &&
          back.selections?.[0]?.sqref === 'C7 D9:E11';
        console.info(intact ? 'CELLFORGE_SMOKE_ROUNDTRIP_OK' : 'CELLFORGE_SMOKE_ROUNDTRIP_LOST');
      } catch (error) {
        console.error(`CELLFORGE_SMOKE_ROUNDTRIP_FAILED: ${messageOf(error)}`);
      }
    },
    [bridge],
  );

  // The recovery smoke test plays the crash out in full: this half modifies the
  // document and arms the timer, and the next launch has to find the copy.
  //
  // The copy is deliberately *not* written here. The timer is the feature — a
  // check that writes the copy itself would prove the writer and the journal
  // work while leaving the part that decides whether a copy is ever written
  // untested, which is the half that loses work in silence.
  const checkAutosave = useCallback(
    async (intervalMs: number | undefined) => {
      try {
        setAutosaveIntervalMs(intervalMs ?? AUTOSAVE_INTERVAL_MS);
        const workbook = createEmptyWorkbook({ firstSheetName: 'Secours' });
        setCellValue(workbook.sheets[0]!, 'A1', 'marqueur de secours');
        handleRef.current?.loadWorkbook(workbook);

        // Both halves of the gate matter. Loading is not editing: a document that
        // counted as modified the moment it appeared would have the timer writing
        // copies of untouched work, and would let the check below pass without
        // proving that the edit is what opened the gate.
        await new Promise((resolve) => setTimeout(resolve, CHECK_SETTLE_MS));
        if (dirtyRef.current) throw new Error('the loaded document was already marked as modified');

        handleRef.current?.setActiveCellValue('marqueur de secours');

        // The interesting failure is a modification the interface never reports:
        // the timer only copies documents it has been told are modified, so a
        // silent edit would mean work that no recovery copy ever protects.
        const deadline = Date.now() + CHECK_TIMEOUT_MS;
        while (!dirtyRef.current && Date.now() < deadline) {
          await new Promise((resolve) => setTimeout(resolve, 50));
        }
        if (!dirtyRef.current) throw new Error('the grid never reported the document as modified');

        const model = handleRef.current?.readWorkbook();
        if (model === undefined) throw new Error('the grid holds no document to copy');
        // What the timer is now expected to write, so the next launch can require
        // that the same work came back rather than merely that something did.
        // Nothing touches the document between this line and the next tick.
        console.info(`CELLFORGE_SMOKE_AUTOSAVE_ARMED: ${describeSize(sizeOf(model))}`);
      } catch (error) {
        console.error(`CELLFORGE_SMOKE_AUTOSAVE_FAILED: ${messageOf(error)}`);
      }
    },
    [],
  );

  // The find smoke test drives the search exactly as the shell does: through the
  // same handle, with the same anchor bookkeeping. What it adds is the one thing
  // the pure search function cannot prove — that the grid actually moved its
  // selection onto each match, which is asked of the active cell afterwards.
  const checkFind = useCallback(async () => {
    try {
      const workbook = createEmptyWorkbook({ firstSheetName: 'Recherche' });
      const sheet = workbook.sheets[0]!;
      setCellValue(sheet, 'A1', 'alpha');
      setCellValue(sheet, 'C3', 'cible');
      setCellValue(sheet, 'D3', 'CIBLE aussi');
      handleRef.current?.loadWorkbook(workbook);
      await new Promise((resolve) => setTimeout(resolve, CHECK_SETTLE_MS));

      const handle = handleRef.current;
      if (handle === undefined) throw new Error('the grid is not ready');

      const visited: string[] = [];
      let anchor: FindPosition | undefined;
      for (let step = 0; step < 4; step += 1) {
        const found = handle.findNext('cible', {}, anchor);
        if (found === undefined) throw new Error(`step ${String(step + 1)} found nothing`);
        // The active cell is what makes this a check of the grid rather than of
        // the search: the search can be right while the selection stays put.
        // The active cell has to *hold* the query, the way the search matched
        // it; a cell selected for any other reason would not.
        const active = handle.getActiveCellText();
        if (!active.toLowerCase().includes('cible')) {
          throw new Error(`step ${String(step + 1)} selected "${active}" instead of the match`);
        }
        visited.push(`${found.match.a1}${found.wrapped ? '*' : ''}`);
        anchor = { sheetId: found.match.sheetId, row: found.match.row, col: found.match.col };
      }

      const exact = handle.findNext('cible', { matchCase: true });
      if (exact?.total !== 1) throw new Error(`case-sensitive search found ${String(exact?.total)} cells`);
      if (handle.findNext('introuvable') !== undefined) throw new Error('a search for nothing found something');

      console.info(`CELLFORGE_SMOKE_FIND_OK: ${visited.join(', ')}`);
      // Reported separately, because a selection is not an edit: if searching
      // marks the document as modified, every search asks the user to save a
      // document nobody changed.
      if (dirtyRef.current) console.info('CELLFORGE_SMOKE_FIND_DIRTY');
    } catch (error) {
      console.error(`CELLFORGE_SMOKE_FIND_FAILED: ${messageOf(error)}`);
    }
  }, []);

  // The model smoke test puts a rich document through the **real** grid. Every
  // other check of that conversion runs on the adapter alone, with no Univer
  // running — and what the grid does with what it is handed is exactly what an
  // ordinary save depends on.
  const checkModel = useCallback(async () => {
    try {
      const reported = (stage: string, problems: string[]): void => {
        const first = problems.slice(0, 3).map((field) => `${field}`);
        console.error(`CELLFORGE_SMOKE_MODEL_LOST: ${stage} | ${String(problems.length)} field(s) | ${first.join(' | ')}`);
      };

      const workbook = richWorkbook();
      handleRef.current?.loadWorkbook(workbook);
      await new Promise((resolve) => setTimeout(resolve, CHECK_SETTLE_MS));

      // Mounting is not editing: a rich document would otherwise arm the autosave
      // timer the moment it is opened.
      if (dirtyRef.current) throw new Error('mounting a document marked it as modified');

      const mounted = handleRef.current?.readWorkbook();
      if (mounted === undefined) throw new Error('the grid gave no document back');
      const onMount = differences(digestOf(workbook), digestOf(mounted));
      if (onMount.length > 0) {
        reported('loaded', onMount);
        return;
      }

      // Then an ordinary edit — typing in a cell that carries a style the grid
      // cannot show in full. This is what the retention rule exists for: the grid
      // reports back a style it rebuilt, and the model's own record has to survive
      // it, which is a claim about Univer rather than about the adapter.
      // A value, not a sentence: the test that keeps user-facing copy in
      // dictionaries looks for accented words, and this is data — an accented
      // value here would be reported as a sentence to translate.
      handleRef.current?.setActiveCellValue('valeur saisie');
      await new Promise((resolve) => setTimeout(resolve, CHECK_SETTLE_MS));
      const expected = richWorkbook();
      // What typing a string into a cell means: the value and the type change, the
      // style does not. `setCellValue` would replace the whole record, which is
      // how the first version of this check reported a loss of its own making.
      const typedIn = expected.sheets[expected.activeSheet]!.cells.get('A1')!;
      typedIn.v = 'valeur saisie';
      typedIn.t = 's';
      const edited = handleRef.current?.readWorkbook();
      if (edited === undefined) throw new Error('the grid gave no document back after an edit');
      const onEdit = differences(digestOf(expected), digestOf(edited));
      if (onEdit.length > 0) {
        reported('edited', onEdit);
        return;
      }

      // What a spreadsheet is for, and what a document comparison cannot prove:
      // a formula typed here is computed, and changing an input recomputes it.
      // The engine is the grid's, and the calculation is asynchronous — the value
      // is simply absent for the first moment — so the check waits for it rather
      // than looking once.
      const computed = async (): Promise<string> => {
        const sum = createEmptyWorkbook({ firstSheetName: 'Somme' });
        const target = sum.sheets[0]!;
        // A text in the range on purpose: it is what the sum ignores, and it is
        // the marker the check will search for to put the cursor on the input it
        // means to change — where the cursor is after a load is the grid's
        // business, and this check is not about that.
        setCellValue(target, 'A1', 'marqueur');
        setCellValue(target, 'A2', 2);
        setCellValue(target, 'A3', 3);
        setFormula(target, 'A4', 'SUM(A1:A3)');
        // No cached value: what a file holds before Excel has ever computed it.
        handleRef.current?.loadWorkbook(sum);
        await new Promise((resolve) => setTimeout(resolve, CHECK_SETTLE_MS));

        const currentSum = (): number | undefined => {
          const current = handleRef.current?.readWorkbook();
          const value = current?.sheets[current.activeSheet]?.cells.get('A4')?.v;
          return typeof value === 'number' ? value : undefined;
        };

        // Waits for the sum to be something in particular, or at least to have
        // moved: waiting for "a number" returns at once on the stale value and
        // would report a recalculation that never happened.
        const waitForSum = async (satisfied: (value: number) => boolean): Promise<number | undefined> => {
          const deadline = Date.now() + CHECK_FORMULA_TIMEOUT_MS;
          while (Date.now() < deadline) {
            const value = currentSum();
            if (value !== undefined && satisfied(value)) return value;
            await new Promise((resolve) => setTimeout(resolve, CHECK_SETTLE_MS));
          }
          return currentSum();
        };

        const typed = await waitForSum(() => true);
        if (handleRef.current?.findNext('marqueur') === undefined) return `no input to change, sum ${String(typed)}`;
        handleRef.current?.setActiveCellValue('10');
        const afterEdit = await waitForSum((value) => value !== typed);
        return `${String(typed)} then ${String(afterEdit)}`;
      };

      const formula = await computed();
      if (formula !== '5 then 15') {
        reported('formula', [`a sum typed here gave ${formula}, expected 5 then 15`]);
        return;
      }

      console.info(`CELLFORGE_SMOKE_MODEL_OK: ${String(Object.keys(digestOf(workbook)).length)} field(s), loaded then edited`);
    } catch (error) {
      console.error(`CELLFORGE_SMOKE_MODEL_FAILED: ${messageOf(error)}`);
    }
  }, []);

  // The corpus check: the same comparison as the model check above, on a file the
  // user actually has. The file layer is measured by `tools/corpus` on those
  // same files, and the grid on a document written for the occasion — this is the
  // one that says what the grid does to a real workbook.
  const checkOpen = useCallback(
    async (path: string) => {
      try {
        const file = await bridge.openPath(path);
        const { model } = await readWorkbookOffThread(file.bytes, { id: `smoke-${file.path}` });
        applyModel(model, undefined, file.path);
        await new Promise((resolve) => setTimeout(resolve, CHECK_SETTLE_MS));

        const mounted = handleRef.current?.readWorkbook();
        if (mounted === undefined) throw new Error('the grid gave no document back');
        const problems = differences(digestOf(model), digestOf(mounted));
        if (problems.length > 0) {
          console.error(
            `CELLFORGE_SMOKE_OPEN_LOST: ${baseName(file.path)} | ${String(problems.length)} field(s)`
              + ` | ${problems.slice(0, 3).join(' | ')}`,
          );
          return;
        }
        console.info(
          `CELLFORGE_SMOKE_OPEN_OK: ${baseName(file.path)}`
            + ` | ${String(model.sheets.length)} sheet(s), ${String(Object.keys(digestOf(model)).length)} field(s)`,
        );
      } catch (error) {
        console.error(`CELLFORGE_SMOKE_OPEN_FAILED: ${baseName(path)}: ${messageOf(error)}`);
      }
    },
    [applyModel, bridge],
  );

  const openDialog = useCallback(
    (
      kind:
        | 'page-setup-pdf'
        | 'goal-seek'
        | 'solver'
        | 'table'
        | 'comment'
        | 'drawing'
        | 'pivot'
        | 'queries'
        | 'external-links'
        | 'sort-filter'
        | 'conditional-format'
        | 'data-validation'
        | 'name-manager'
        | 'hyperlink'
        | 'paste-special'
        | 'remove-duplicates'
        | 'text-to-columns'
        | 'sparkline'
        | 'formula-audit'
        | 'rich-text'
        | 'scripts'
        | 'protect-sheet'
        | 'slicer'
        | 'threaded-comments',
    ) => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return;
      const selection = handleRef.current?.getActiveSelectionA1() ?? '';
      const firstCell = (selection.split(':')[0] || 'A1').replace(/\$/g, '');
      const sheetIndex = model.activeSheet;
      switch (kind) {
        case 'page-setup-pdf':
          setActiveDialog({ kind, workbook: model, sheetIndex });
          return;
        case 'goal-seek':
        case 'solver':
          setActiveDialog({ kind, initialCell: firstCell });
          return;
        case 'table':
        case 'pivot':
        case 'sort-filter':
        case 'conditional-format':
        case 'data-validation':
        case 'name-manager':
          setActiveDialog({ kind, workbook: model, sheetIndex, initialRange: selection });
          return;
        case 'comment':
        case 'drawing':
        case 'hyperlink':
          setActiveDialog({ kind, workbook: model, sheetIndex, initialCell: firstCell });
          return;
        case 'paste-special':
          setActiveDialog({ kind, workbook: model, sheetIndex, initialSource: selection || 'A1', initialTarget: firstCell });
          return;
        case 'remove-duplicates':
          setActiveDialog({ kind: 'data-tools', workbook: model, sheetIndex, initialRange: selection, tab: 'duplicates' });
          return;
        case 'text-to-columns':
          setActiveDialog({ kind: 'data-tools', workbook: model, sheetIndex, initialRange: selection, tab: 'textToCols' });
          return;
        case 'sparkline':
          setActiveDialog({ kind: 'sparkline', workbook: model, sheetIndex, initialCell: firstCell, initialRange: selection });
          return;
        case 'formula-audit': {
          const sheet = model.sheets[sheetIndex] ?? model.sheets[0];
          if (sheet === undefined) return;
          const result = auditCellFormula(model, sheet.name, firstCell);
          const snapshot: FormulaAuditSnapshot = {
            sheet: result.sheet,
            cell: result.cell,
            ...(result.formula === undefined ? {} : { formula: result.formula }),
            precedents: result.precedents.map((ref) => ({
              sheet: ref.sheet,
              rangeA1: ref.rangeA1,
              label: ref.label,
              fromRow: ref.from.row,
              fromCol: ref.from.col,
              toRow: ref.to.row,
              toCol: ref.to.col,
            })),
            dependents: result.dependents.map((ref) => ({
              sheet: ref.sheet,
              rangeA1: ref.rangeA1,
              label: ref.label,
              fromRow: ref.from.row,
              fromCol: ref.from.col,
              toRow: ref.to.row,
              toCol: ref.to.col,
            })),
            steps: result.steps,
            ...(result.finalResult === undefined ? {} : { finalResult: result.finalResult }),
            ...(result.error === undefined ? {} : { error: result.error }),
          };
          setActiveDialog({ kind: 'formula-audit', audit: snapshot, showFormulas: sheet.showFormulas === true });
          return;
        }
        case 'rich-text':
          setActiveDialog({ kind: 'rich-text', workbook: model, sheetIndex, cellKey: firstCell });
          return;
        case 'scripts':
          setActiveDialog({ kind: 'scripts', workbook: model });
          return;
        case 'protect-sheet':
          setActiveDialog({ kind: 'protect-sheet', workbook: model, sheetIndex, selectionRange: selection || firstCell });
          return;
        case 'slicer':
          setActiveDialog({ kind: 'slicer', workbook: model, sheetIndex });
          return;
        case 'threaded-comments':
          setActiveDialog({ kind: 'threaded-comments', workbook: model, sheetIndex, initialCell: firstCell });
          return;
        case 'queries':
        case 'external-links':
          setActiveDialog({ kind, workbook: model });
          return;
      }
    },
    [],
  );

  const commitWorkbookMutation = useCallback((nextModel: WorkbookModel, nextNotice?: string) => {
    editVersionRef.current += 1;
    handleRef.current?.loadWorkbook(nextModel, { dirty: true });
    dirtyRef.current = true;
    setDirty(true);
    setActiveDialog((current) => {
      if (current === undefined || !('workbook' in current)) return current;
      return { ...current, workbook: nextModel };
    });
    setPivotPanelWorkbook((current) =>
      current === undefined ? undefined : { workbook: nextModel, sheetIndex: nextModel.activeSheet },
    );
    if (nextNotice !== undefined) setNotice(nextNotice);
  }, []);

  const toggleShowFormulas = useCallback(() => {
    const model = handleRef.current?.readWorkbook();
    if (model === undefined) return;
    const next = cloneWorkbook(model);
    const sheet = next.sheets[next.activeSheet] ?? next.sheets[0];
    if (sheet === undefined) return;
    const enabled = sheet.showFormulas !== true;
    sheet.showFormulas = enabled;
    commitWorkbookMutation(next, appCopy.showFormulasNotice(enabled));
    setActiveDialog((current) =>
      current?.kind === 'formula-audit' ? { ...current, showFormulas: enabled } : current,
    );
  }, [appCopy, commitWorkbookMutation]);

  const runFlashFill = useCallback(() => {
    const model = handleRef.current?.readWorkbook();
    if (model === undefined) return;
    const next = cloneWorkbook(model);
    const sheet = next.sheets[next.activeSheet] ?? next.sheets[0];
    if (sheet === undefined) return;
    const selection = handleRef.current?.getActiveSelectionA1() ?? 'B2';
    const range = parseRange(selection.replace(/\$/g, '')) ?? {
      start: { row: 1, col: 1 },
      end: { row: 1, col: 1 },
    };
    const result = applyFlashFill(sheet, range);
    if (result.filledCount > 0) {
      commitWorkbookMutation(next, appCopy.flashFillNotice(result.filledCount));
    } else {
      setNotice(appCopy.flashFillNotice(0));
    }
  }, [appCopy, commitWorkbookMutation]);

  const togglePivotPanel = useCallback(() => {
    setPivotPanelWorkbook((current) => {
      if (current !== undefined) return undefined;
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return undefined;
      return { workbook: model, sheetIndex: model.activeSheet };
    });
  }, []);

  const updateFreezePanes = useCallback(
    (mode: 'active' | 'topRow' | 'firstCol' | 'unfreeze') => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return;
      const next = cloneWorkbook(model);
      const sheet = next.sheets[next.activeSheet] ?? next.sheets[0];
      if (sheet === undefined) return;
      if (mode === 'topRow') freezeTopRow(sheet);
      else if (mode === 'firstCol') freezeFirstColumn(sheet);
      else if (mode === 'unfreeze') unfreezePanes(sheet);
      else {
        const selection = handleRef.current?.getActiveSelectionA1() ?? 'A2';
        const first = (selection.split(':')[0] ?? 'A2').replace(/\$/g, '').toUpperCase();
        freezePanesAt(sheet, first || 'A2');
      }
      commitWorkbookMutation(next, appCopy.panesUpdatedNotice);
    },
    [appCopy.panesUpdatedNotice, commitWorkbookMutation],
  );

  const openHyperlinkTarget = useCallback((target: string) => {
    if (!isAllowedHyperlinkTarget(target)) return;
    if (target.startsWith('#')) {
      const body = target.slice(1);
      const bang = body.lastIndexOf('!');
      const sheetName = bang >= 0 ? body.slice(0, bang).replace(/^'|'$/g, '').replace(/''/g, "'") : undefined;
      const refText = (bang >= 0 ? body.slice(bang + 1) : body).split(':')[0] ?? 'A1';
      handleRef.current?.goToCell(sheetName, refText);
      return;
    }
    window.open(target, '_blank', 'noopener,noreferrer');
  }, []);

  const savePageSetup = useCallback(
    (sheetIndex: number, setup: PageSetupModel) => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return;
      const next = cloneWorkbook(model);
      const sheet = next.sheets[sheetIndex] ?? next.sheets[0];
      if (sheet === undefined) return;
      setPageSetup(sheet, setup);
      commitWorkbookMutation(next, appCopy.pageSetupSavedNotice);
    },
    [appCopy.pageSetupSavedNotice, commitWorkbookMutation],
  );

  const exportPdf = useCallback(
    async (sheetIndex: number, setup: PageSetupModel): Promise<void> => {
      if (window.cellforge === undefined) {
        setNotice(appCopy.noFileAccess);
        return;
      }
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return;
      const next = cloneWorkbook(model);
      const sheet = next.sheets[sheetIndex] ?? next.sheets[0];
      if (sheet === undefined) return;
      setPageSetup(sheet, setup);
      const exported = await workbookToPdfOffThread(next, { sheets: [sheetIndex], fileName: documentName });
      const result = await bridge.exportPdf({
        suggestedName: suggestedPdfName(documentName),
        bytes: exported.bytes,
      });
      if (result.canceled || result.path === undefined) return;
      commitWorkbookMutation(next, appCopy.pdfExportedNotice(baseName(result.path), exported.pageCount));
    },
    [appCopy, bridge, commitWorkbookMutation, documentName],
  );

  const runGoalSeek = useCallback(
    async (draft: GoalSeekDialogDraft, apply: boolean) => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) throw new Error('No active workbook');
      const sheetName = model.sheets[model.activeSheet]?.name;
      const { result, model: updated } = await goalSeekOffThread(
        model,
        {
          target: draft.target,
          value: draft.value,
          changing: draft.changing,
          ...(sheetName === undefined ? {} : { sheet: sheetName }),
          ...(draft.min === undefined ? {} : { min: draft.min }),
          ...(draft.max === undefined ? {} : { max: draft.max }),
        },
        { apply },
      );
      if (apply && result.applied) {
        commitWorkbookMutation(updated, appCopy.analysisAppliedNotice);
      }
      return result;
    },
    [appCopy.analysisAppliedNotice, commitWorkbookMutation],
  );

  const runSolver = useCallback(
    async (draft: SolverDialogDraft, apply: boolean) => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) throw new Error('No active workbook');
      const sheetName = model.sheets[model.activeSheet]?.name;
      const { outcome, model: updated } = await solveWorkbookOffThread(
        model,
        {
          objective: draft.objective,
          goal: draft.goal,
          ...(draft.value === undefined ? {} : { value: draft.value }),
          variables: draft.variables,
          constraints: draft.constraints,
          nonNegative: draft.nonNegative,
          method: draft.method,
          ...(sheetName === undefined ? {} : { sheet: sheetName }),
        },
        { apply },
      );
      lastSolverOutcomeRef.current = outcome;
      if (apply && outcome.applied) {
        commitWorkbookMutation(updated, appCopy.analysisAppliedNotice);
      }
      return outcome;
    },
    [appCopy.analysisAppliedNotice, commitWorkbookMutation],
  );

  const saveSolverModel = useCallback(
    (draft: SolverDialogDraft) => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return;
      const next = cloneWorkbook(model);
      const sheet = next.sheets[next.activeSheet] ?? next.sheets[0];
      if (sheet === undefined) return;
      saveSolverModelToWorkbook(next, sheet.name, {
        objective: draft.objective,
        goal: draft.goal,
        ...(draft.value === undefined ? {} : { value: draft.value }),
        variables: draft.variables,
        constraints: draft.constraints,
        nonNegative: draft.nonNegative,
        method: draft.method,
        sheet: sheet.name,
      });
      commitWorkbookMutation(next, appCopy.solverModelSavedNotice);
    },
    [appCopy.solverModelSavedNotice, commitWorkbookMutation],
  );

  const loadSolverModel = useCallback((): SolverDialogDraft | undefined => {
    const model = handleRef.current?.readWorkbook();
    if (model === undefined) return undefined;
    const sheet = model.sheets[model.activeSheet] ?? model.sheets[0];
    if (sheet === undefined) return undefined;
    const loaded = loadSolverModelFromWorkbook(model, sheet.name);
    if (loaded === undefined) return undefined;
    setNotice(appCopy.solverModelLoadedNotice);
    return {
      objective: loaded.objective,
      goal: loaded.goal,
      ...(loaded.value === undefined ? {} : { value: loaded.value }),
      variables: [...loaded.variables],
      constraints: [...(loaded.constraints ?? [])],
      nonNegative: loaded.nonNegative ?? true,
      method: loaded.method ?? 'auto',
    };
  }, [appCopy.solverModelLoadedNotice]);

  const createSolverReport = useCallback(
    (draft: SolverDialogDraft) => {
      const outcome = lastSolverOutcomeRef.current;
      const model = handleRef.current?.readWorkbook();
      if (outcome === undefined || model === undefined) return;
      const next = cloneWorkbook(model);
      const sheet = next.sheets[next.activeSheet] ?? next.sheets[0];
      const reportSheet = createSolverReportSheet(
        next,
        {
          objective: draft.objective,
          goal: draft.goal,
          ...(draft.value === undefined ? {} : { value: draft.value }),
          variables: draft.variables,
          constraints: draft.constraints,
          nonNegative: draft.nonNegative,
          method: draft.method,
          ...(sheet === undefined ? {} : { sheet: sheet.name }),
        },
        outcome,
        { locale },
      );
      next.activeSheet = next.sheets.length - 1;
      commitWorkbookMutation(next, appCopy.solverReportCreatedNotice(reportSheet.name));
    },
    [appCopy, commitWorkbookMutation, locale],
  );

  const queryHost = useMemo<QueryHost>(
    () => ({
      readText: (filePath: string) => bridge.readDataFile(filePath),
      fetchText: (url: string) => bridge.fetchQueryUrl(url),
    }),
    [bridge],
  );

  const createAndRunQuery = useCallback(
    async (workbookWithQuery: WorkbookModel, queryName: string): Promise<void> => {
      const next = cloneWorkbook(workbookWithQuery);
      const result = await refreshQuery(next, queryName, queryHost, {
        refreshedAt: new Date().toISOString(),
      });
      if (result.status === 'failed') {
        throw new Error(result.error ?? 'Query refresh failed');
      }
      commitWorkbookMutation(next, appCopy.queriesRefreshedNotice(1, 0));
    },
    [appCopy, commitWorkbookMutation, queryHost],
  );

  const refreshOneQuery = useCallback(
    async (queryName: string): Promise<void> => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return;
      const next = cloneWorkbook(model);
      const result = await refreshQuery(next, queryName, queryHost, {
        refreshedAt: new Date().toISOString(),
      });
      if (result.status === 'failed') {
        throw new Error(result.error ?? 'Query refresh failed');
      }
      commitWorkbookMutation(next, appCopy.queriesRefreshedNotice(1, 0));
    },
    [appCopy, commitWorkbookMutation, queryHost],
  );

  const refreshAllQueriesAction = useCallback(async (): Promise<void> => {
    const model = handleRef.current?.readWorkbook();
    if (model === undefined) return;
    const next = cloneWorkbook(model);
    const results = await refreshQueries(next, queryHost, {
      refreshedAt: new Date().toISOString(),
    });
    const refreshed = results.filter((entry) => entry.status === 'refreshed').length;
    const failed = results.length - refreshed;
    if (refreshed > 0) commitWorkbookMutation(next, appCopy.queriesRefreshedNotice(refreshed, failed));
    else if (failed > 0) throw new Error(results.find((entry) => entry.error !== undefined)?.error ?? 'Refresh failed');
  }, [appCopy, commitWorkbookMutation, queryHost]);

  const refreshExternalLinkFromFile = useCallback(
    async (linkId: string): Promise<void> => {
      if (window.cellforge === undefined) {
        setNotice(appCopy.noFileAccess);
        return;
      }
      const picked = await bridge.pickWorkbookBytes();
      if (picked === null) return;
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return;
      const next = cloneWorkbook(model);
      const outcomes = await refreshExternalLinks(next, {
        only: [linkId],
        resolve: () => picked.bytes,
        read: (bytes) => readWorkbookOffThread(bytes),
      });
      const first = outcomes[0];
      if (first === undefined || first.status !== 'refreshed') {
        throw new Error(`Could not refresh link from ${picked.name}`);
      }
      const updatedCount = first.result?.changedCells ?? 0;
      commitWorkbookMutation(next, appCopy.externalLinkRefreshedNotice(picked.name, updatedCount));
    },
    [appCopy, bridge, commitWorkbookMutation],
  );

  const runCommand = useCallback(
    (message: CommandMessage) => {
      switch (message.command) {
        case 'new':
          void newWorkbook();
          return;
        case 'open':
          void open();
          return;
        case 'open-recent':
          if (message.path !== undefined) void openByPath(message.path);
          return;
        case 'save':
          void save(false);
          return;
        case 'save-as':
          void save(true);
          return;
        case 'save-encrypted':
          setActiveDialog({ kind: 'password-save' });
          return;
        case 'undo':
          handleRef.current?.undo();
          return;
        case 'redo':
          handleRef.current?.redo();
          return;
        case 'close-requested':
          void closeRequested();
          return;
        case 'import-csv':
          void importCsv();
          return;
        case 'export-csv':
          void exportCsv();
          return;
        case 'page-setup-pdf':
          openDialog('page-setup-pdf');
          return;
        case 'check-roundtrip':
          void checkRoundTrip(message.path);
          return;
        case 'check-autosave':
          void checkAutosave(message.intervalMs);
          return;
        case 'check-find':
          void checkFind();
          return;
        case 'check-model':
          void checkModel();
          return;
        case 'check-open':
          if (message.path !== undefined) void checkOpen(message.path);
          return;
        case 'find':
          setFindRequest((request) => request + 1);
          return;
        case 'replace':
          setReplaceRequest((request) => request + 1);
          return;
        case 'paste-special':
          openDialog('paste-special');
          return;
        case 'insert-chart':
          handleRef.current?.insertChart();
          return;
        case 'insert-sparkline':
          openDialog('sparkline');
          return;
        case 'insert-table':
          openDialog('table');
          return;
        case 'insert-pivot':
          openDialog('pivot');
          return;
        case 'insert-slicer':
          openDialog('slicer');
          return;
        case 'pivot-panel':
          togglePivotPanel();
          return;
        case 'insert-comment':
          openDialog('comment');
          return;
        case 'threaded-comments':
          openDialog('threaded-comments');
          return;
        case 'insert-drawing':
          openDialog('drawing');
          return;
        case 'insert-hyperlink':
          openDialog('hyperlink');
          return;
        case 'sort-filter':
          openDialog('sort-filter');
          return;
        case 'conditional-format':
          openDialog('conditional-format');
          return;
        case 'data-validation':
          openDialog('data-validation');
          return;
        case 'name-manager':
          openDialog('name-manager');
          return;
        case 'remove-duplicates':
          openDialog('remove-duplicates');
          return;
        case 'text-to-columns':
          openDialog('text-to-columns');
          return;
        case 'manage-queries':
          openDialog('queries');
          return;
        case 'manage-external-links':
          openDialog('external-links');
          return;
        case 'goal-seek':
          openDialog('goal-seek');
          return;
        case 'solver':
          openDialog('solver');
          return;
        case 'flash-fill':
          runFlashFill();
          return;
        case 'toggle-formulas':
          toggleShowFormulas();
          return;
        case 'formula-audit':
          openDialog('formula-audit');
          return;
        case 'edit-rich-text':
          openDialog('rich-text');
          return;
        case 'automation-scripts':
          openDialog('scripts');
          return;
        case 'protect-sheet':
          openDialog('protect-sheet');
          return;
        case 'freeze-panes':
          updateFreezePanes('active');
          return;
        case 'freeze-top-row':
          updateFreezePanes('topRow');
          return;
        case 'freeze-first-col':
          updateFreezePanes('firstCol');
          return;
        case 'unfreeze-panes':
          updateFreezePanes('unfreeze');
          return;
        case 'command-palette':
          setPaletteRequest((request) => request + 1);
          return;
        case 'shortcuts':
          setShortcutsRequest((request) => request + 1);
          return;
        case 'check-updates':
          void bridge.checkUpdates(true);
          return;
        default:
          return;
      }
    },
    [
      bridge,
      checkAutosave,
      checkFind,
      checkModel,
      checkOpen,
      checkRoundTrip,
      closeRequested,
      exportCsv,
      importCsv,
      newWorkbook,
      open,
      openByPath,
      openDialog,
      runFlashFill,
      save,
      togglePivotPanel,
      toggleShowFormulas,
      updateFreezePanes,
    ],
  );

  useEffect(() => bridge.onCommand(runCommand), [bridge, runCommand]);
  useEffect(() => bridge.onOpenRequested((path) => void openByPath(path)), [bridge, openByPath]);

  const [updateStatus, setUpdateStatus] = useState<UpdateStatus>({
    state: 'idle',
    currentVersion: APP_VERSION,
  });
  useEffect(() => {
    let active = true;
    void bridge
      .getUpdateStatus()
      .then((status) => {
        if (active) setUpdateStatus(status);
      })
      .catch(() => undefined);
    const unsub = bridge.onUpdateStatus((status) => {
      if (active) setUpdateStatus(status);
    });
    return () => {
      active = false;
      unsub();
    };
  }, [bridge]);

  const updateBadge = useMemo<UpdateBadgeInfo>(() => {
    const v = updateStatus.currentVersion;
    if (updateStatus.state === 'available') {
      return {
        label: appCopy.updateAvailableLabel(updateStatus.latestVersion),
        tone: 'available',
        title: appCopy.updateAvailableTitle(updateStatus.latestVersion),
        onClick: () => {
          void bridge.installUpdate();
        },
      };
    }
    if (updateStatus.state === 'installing') {
      return {
        label: appCopy.updateInstallingLabel,
        tone: 'busy',
        title: appCopy.updateInstallingTitle(updateStatus.latestVersion),
        onClick: () => undefined,
      };
    }
    if (updateStatus.state === 'checking') {
      return {
        label: `v${v} ...`,
        tone: 'neutral',
        title: appCopy.updateCheckingTitle,
        onClick: () => undefined,
      };
    }
    if (updateStatus.state === 'up-to-date') {
      return {
        label: `v${v} ✓`,
        tone: 'ok',
        title: appCopy.updateUpToDateTitle(v),
        onClick: () => {
          void bridge.checkUpdates(true);
        },
      };
    }
    return {
      label: `v${v}`,
      tone: 'neutral',
      title:
        updateStatus.state === 'failed'
          ? appCopy.updateFailedTitle(updateStatus.message)
          : appCopy.updateIdleTitle(v),
      onClick: () => {
        void bridge.checkUpdates(true);
      },
    };
  }, [appCopy, bridge, updateStatus]);

  const onGridReady = useCallback((handle: GridHandle) => {
    handleRef.current = handle;
    const pending = pendingLoadRef.current;
    if (pending !== undefined) {
      pendingLoadRef.current = undefined;
      handle.loadWorkbook(pending.model, { dirty: pending.dirty });
    }
  }, []);

  const onDocumentEdit = useCallback(() => {
    editVersionRef.current += 1;
  }, []);

  const onDirtyChange = useCallback((next: boolean) => {
    if (next) editVersionRef.current += 1;
    dirtyRef.current = next;
    setDirty(next);
  }, []);

  // Twenty seconds is the balance between losing work and copying a document
  // nobody is touching: the check on `dirtyRef` is what keeps an idle
  // application from rewriting the same file all afternoon. The interval is held
  // in state rather than read from a constant so that the smoke check can ask for
  // a shorter one — waiting twenty seconds for a tick would make the crash
  // scenario a minute long.
  useEffect(() => {
    if (window.cellforge === undefined) return undefined;
    const timer = setInterval(() => {
      if (!dirtyRef.current) return;
      void saveRecoveryCopy();
    }, autosaveIntervalMs);
    return () => clearInterval(timer);
  }, [autosaveIntervalMs, saveRecoveryCopy]);

  useEffect(() => () => disposeIoWorker(), []);

  // A copy left behind by a previous run is unsaved work by definition, so it is
  // loaded as a modified document: the user is told where it came from, and
  // saving or discarding it goes through the paths that already exist.
  useEffect(() => {
    if (window.cellforge === undefined || recoveryRanRef.current) return;
    recoveryRanRef.current = true;
    void (async () => {
      try {
        const recovered = await bridge.recoverDocument();
        if (recovered === null || documentReplacedRef.current) return;
        const { model, report } = await readWorkbookOffThread(recovered.bytes, { id: 'workbook-recovered' });
        if (documentReplacedRef.current) return;
        if (handleRef.current !== undefined) {
          pendingLoadRef.current = undefined;
          handleRef.current.loadWorkbook(model, { dirty: true });
        } else {
          pendingLoadRef.current = { model, dirty: true };
        }
        pathRef.current = recovered.documentPath;
        setDocumentPath(recovered.documentPath);
        dirtyRef.current = true;
        setDirty(true);
        showLosses(report, true);
        setNotice(`${copy.recoveryRestored} — ${recovered.name} (${recovered.savedAt})`);
        // Counts rather than contents: a recovery smoke test needs to know the
        // work came back, and this log may end up in a bug report.
        console.info(`CELLFORGE_RECOVERY_RESTORED: ${describeSize(sizeOf(model))}`);
      } catch (error) {
        setNotice(`${copy.openFailed} : ${messageOf(error)}`);
      }
    })();
  }, [bridge, copy.openFailed, copy.recoveryRestored, showLosses]);

  const paletteExtraCommands = useMemo<readonly PaletteCommand[]>(() => {
    const isMac = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform || navigator.userAgent);
    const mod = isMac ? '⌘' : 'Ctrl+';
    const shift = isMac ? '⇧' : 'Shift+';
    return [
      {
        id: 'paste-special',
        category: copy.categoryEdit,
        label: copy.pasteSpecialTitle,
        shortcut: `${mod}${shift}V`,
        run: () => openDialog('paste-special'),
      },
      {
        id: 'insert-sparkline',
        category: copy.categoryInsert,
        label: copy.sparklineDialogTitle,
        run: () => openDialog('sparkline'),
      },
      {
        id: 'pivot-panel',
        category: copy.categoryView,
        label: copy.pivotPanelTitle,
        run: togglePivotPanel,
      },
      {
        id: 'insert-table',
        category: copy.categoryInsert,
        label: copy.tableDialogTitle,
        shortcut: `${mod}T`,
        run: () => openDialog('table'),
      },
      {
        id: 'insert-pivot',
        category: copy.categoryInsert,
        label: copy.pivotDialogTitle,
        shortcut: `${mod}${shift}D`,
        run: () => openDialog('pivot'),
      },
      {
        id: 'insert-comment',
        category: copy.categoryInsert,
        label: copy.commentDialogTitle,
        shortcut: `${mod}${shift}M`,
        run: () => openDialog('comment'),
      },
      {
        id: 'insert-drawing',
        category: copy.categoryInsert,
        label: copy.drawingDialogTitle,
        run: () => openDialog('drawing'),
      },
      {
        id: 'insert-hyperlink',
        category: copy.categoryInsert,
        label: copy.hyperlinkTitle,
        shortcut: `${mod}K`,
        run: () => openDialog('hyperlink'),
      },
      {
        id: 'sort-filter',
        category: copy.categoryData,
        label: copy.sortFilterTitle,
        shortcut: `${mod}${shift}F`,
        run: () => openDialog('sort-filter'),
      },
      {
        id: 'conditional-format',
        category: copy.categoryData,
        label: copy.cfTitle,
        run: () => openDialog('conditional-format'),
      },
      {
        id: 'data-validation',
        category: copy.categoryData,
        label: copy.dvTitle,
        run: () => openDialog('data-validation'),
      },
      {
        id: 'remove-duplicates',
        category: copy.categoryData,
        label: copy.dataToolsTabDuplicates,
        run: () => openDialog('remove-duplicates'),
      },
      {
        id: 'text-to-columns',
        category: copy.categoryData,
        label: copy.dataToolsTabTextToCols,
        run: () => openDialog('text-to-columns'),
      },
      {
        id: 'name-manager',
        category: copy.categoryData,
        label: copy.nameManagerTitle,
        shortcut: `${mod}F3`,
        run: () => openDialog('name-manager'),
      },
      {
        id: 'manage-queries',
        category: copy.categoryData,
        label: copy.queriesDialogTitle,
        run: () => openDialog('queries'),
      },
      {
        id: 'manage-external-links',
        category: copy.categoryData,
        label: copy.externalLinksTitle,
        run: () => openDialog('external-links'),
      },
      {
        id: 'goal-seek',
        category: copy.categoryAnalysis,
        label: copy.goalSeekTitle,
        shortcut: `${mod}${shift}K`,
        run: () => openDialog('goal-seek'),
      },
      {
        id: 'solver',
        category: copy.categoryAnalysis,
        label: copy.solverTitle,
        shortcut: `${mod}${shift}L`,
        run: () => openDialog('solver'),
      },
      {
        id: 'formula-audit',
        category: copy.categoryAnalysis,
        label: copy.auditDialogTitle,
        shortcut: `${mod}${shift}A`,
        run: () => openDialog('formula-audit'),
      },
      {
        id: 'automation-scripts',
        category: copy.categoryAnalysis,
        label: copy.scriptsDialogTitle,
        run: () => openDialog('scripts'),
      },
      {
        id: 'protect-sheet',
        category: copy.categoryAnalysis,
        label: copy.protectionTitle,
        run: () => openDialog('protect-sheet'),
      },
      {
        id: 'insert-slicer',
        category: copy.categoryInsert,
        label: copy.slicerDialogTitle,
        run: () => openDialog('slicer'),
      },
      {
        id: 'threaded-comments',
        category: copy.categoryInsert,
        label: copy.threadedDialogTitle,
        run: () => openDialog('threaded-comments'),
      },
      {
        id: 'save-encrypted',
        category: copy.categoryFile,
        label: copy.passwordSaveTitle,
        run: () => setActiveDialog({ kind: 'password-save' }),
      },
      {
        id: 'flash-fill',
        category: copy.categoryData,
        label: copy.flashFillLabel,
        shortcut: `${mod}E`,
        run: runFlashFill,
      },
      {
        id: 'edit-rich-text',
        category: copy.categoryEdit,
        label: copy.richTextDialogTitle,
        run: () => openDialog('rich-text'),
      },
      {
        id: 'toggle-formulas',
        category: copy.categoryView,
        label: copy.auditShowFormulas,
        shortcut: `${mod}\``,
        run: toggleShowFormulas,
      },
      {
        id: 'freeze-panes',
        category: copy.categoryView,
        label: copy.freezePanes,
        run: () => updateFreezePanes('active'),
      },
      {
        id: 'freeze-top-row',
        category: copy.categoryView,
        label: copy.freezeTopRow,
        run: () => updateFreezePanes('topRow'),
      },
      {
        id: 'freeze-first-col',
        category: copy.categoryView,
        label: copy.freezeFirstCol,
        run: () => updateFreezePanes('firstCol'),
      },
      {
        id: 'unfreeze-panes',
        category: copy.categoryView,
        label: copy.unfreezePanes,
        run: () => updateFreezePanes('unfreeze'),
      },
    ];
  }, [copy, openDialog, runFlashFill, togglePivotPanel, toggleShowFormulas, updateFreezePanes]);

  return (
    <>
      <AppShell
        locale={locale}
        appVersion={APP_VERSION}
        documentName={documentName}
        dirty={dirty}
        findRequest={findRequest}
        replaceRequest={replaceRequest}
        paletteRequest={paletteRequest}
        shortcutsRequest={shortcutsRequest}
        extraCommands={paletteExtraCommands}
        updateBadge={updateBadge}
        onOpenHyperlink={openHyperlinkTarget}
        onValidationRejected={(reason) => setNotice(appCopy.validationRejectedNotice(reason))}
        onProtectionRejected={(reason) => setNotice(reason)}
        onEditComment={(cellRef) => {
          const model = handleRef.current?.readWorkbook();
          if (model === undefined) return;
          setActiveDialog({ kind: 'comment', workbook: model, sheetIndex: model.activeSheet, initialCell: cellRef });
        }}
        onEditThreadedComment={(cellRef) => {
          const model = handleRef.current?.readWorkbook();
          if (model === undefined) return;
          setActiveDialog({
            kind: 'threaded-comments',
            workbook: model,
            sheetIndex: model.activeSheet,
            initialCell: cellRef,
          });
        }}
        onEditDrawing={() => openDialog('drawing')}
        {...(auditArrows.length === 0 ? {} : { auditArrows })}
        {...(pivotPanelWorkbook === undefined
          ? {}
          : {
              sidePanel: (
                <PivotSidePanel
                  copy={copy}
                  workbook={pivotPanelWorkbook.workbook}
                  sheetIndex={pivotPanelWorkbook.sheetIndex}
                  onClose={() => setPivotPanelWorkbook(undefined)}
                  onCommit={(next, detailSheetName) =>
                    commitWorkbookMutation(
                      next,
                      detailSheetName === undefined ? undefined : appCopy.pivotDrillDownNotice(detailSheetName),
                    )
                  }
                />
              ),
            })}
        {...(warning.length === 0 ? {} : { warning })}
        {...(notice === undefined ? {} : { notice })}
        onDismissNotice={() => setNotice(undefined)}
        onGridReady={onGridReady}
        onOpen={() => void open()}
        onSave={() => void save(false)}
        onSaveAs={() => void save(true)}
        onNew={() => void newWorkbook()}
        onImportCsv={() => void importCsv()}
        onExportCsv={() => void exportCsv()}
        onPageSetupPdf={() => openDialog('page-setup-pdf')}
        onDirtyChange={onDirtyChange}
        onDocumentEdit={onDocumentEdit}
      />
      {activeDialog?.kind === 'page-setup-pdf' ? (
        <PageSetupPdfDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          onClose={() => setActiveDialog(undefined)}
          onSavePageSetup={(setup) => savePageSetup(activeDialog.sheetIndex, setup)}
          onExportPdf={(setup) => exportPdf(activeDialog.sheetIndex, setup)}
          onPrint={async (setup) => {
            savePageSetup(activeDialog.sheetIndex, setup);
            await bridge.printPage();
          }}
        />
      ) : null}
      {activeDialog?.kind === 'goal-seek' ? (
        <GoalSeekDialog
          copy={copy}
          initialTargetCell={activeDialog.initialCell}
          onClose={() => setActiveDialog(undefined)}
          onRun={runGoalSeek}
        />
      ) : null}
      {activeDialog?.kind === 'solver' ? (
        <SolverDialog
          copy={copy}
          initialObjectiveCell={activeDialog.initialCell}
          onClose={() => setActiveDialog(undefined)}
          onRun={runSolver}
          onSaveModel={saveSolverModel}
          onLoadModel={loadSolverModel}
          onCreateReport={(draft) => createSolverReport(draft)}
        />
      ) : null}
      {activeDialog?.kind === 'table' ? (
        <TableDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialRange={activeDialog.initialRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'comment' ? (
        <CommentDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialCell={activeDialog.initialCell}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'drawing' ? (
        <DrawingDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialCell={activeDialog.initialCell}
          onClose={() => setActiveDialog(undefined)}
          onPickImage={() => bridge.pickImage()}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'pivot' ? (
        <PivotDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialRange={activeDialog.initialRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'queries' ? (
        <QueriesDialog
          copy={copy}
          workbook={activeDialog.workbook}
          onClose={() => setActiveDialog(undefined)}
          onPickDataFile={() => bridge.pickDataFile()}
          onCreateAndRun={createAndRunQuery}
          onRefreshQuery={refreshOneQuery}
          onRefreshAll={refreshAllQueriesAction}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'external-links' ? (
        <ExternalLinksDialog
          copy={copy}
          workbook={activeDialog.workbook}
          onClose={() => setActiveDialog(undefined)}
          onRefreshLinkFromFile={refreshExternalLinkFromFile}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'sort-filter' ? (
        <SortFilterDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialRange={activeDialog.initialRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'conditional-format' ? (
        <ConditionalFormatDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialRange={activeDialog.initialRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'data-validation' ? (
        <DataValidationDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialRange={activeDialog.initialRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'name-manager' ? (
        <NameManagerDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialRange={activeDialog.initialRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'hyperlink' ? (
        <HyperlinkDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialCell={activeDialog.initialCell}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
          onOpenHyperlink={openHyperlinkTarget}
        />
      ) : null}
      {activeDialog?.kind === 'paste-special' ? (
        <PasteSpecialDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialSource={activeDialog.initialSource}
          initialTarget={activeDialog.initialTarget}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'data-tools' ? (
        <DataToolsDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialRange={activeDialog.initialRange}
          initialTab={activeDialog.tab}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next, detail) => {
            const msg =
              detail?.removedDuplicates !== undefined
                ? appCopy.duplicatesRemovedNotice(detail.removedDuplicates)
                : detail?.splitRows !== undefined
                  ? appCopy.textToColsNotice(detail.splitRows, detail.maxColumns ?? 0)
                  : undefined;
            commitWorkbookMutation(next, msg);
          }}
        />
      ) : null}
      {activeDialog?.kind === 'sparkline' ? (
        <SparklineDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialCell={activeDialog.initialCell}
          initialRange={activeDialog.initialRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'formula-audit' ? (
        <FormulaAuditDialog
          copy={copy}
          audit={activeDialog.audit}
          showFormulas={activeDialog.showFormulas}
          onClose={() => setActiveDialog(undefined)}
          onToggleShowFormulas={toggleShowFormulas}
          onClearArrows={() => setAuditArrows([])}
          onJumpToCell={(sheetName, a1) => handleRef.current?.goToCell(sheetName, a1)}
          onTracePrecedents={() => {
            const target = parseCellKey(activeDialog.audit.cell);
            if (target === undefined) return;
            const arrows: AuditArrow[] = activeDialog.audit.precedents
              .filter((ref) => ref.sheet.toLowerCase() === activeDialog.audit.sheet.toLowerCase())
              .map((ref) => ({
                sheetName: activeDialog.audit.sheet,
                fromRow: ref.fromRow,
                fromCol: ref.fromCol,
                toRow: target.row,
                toCol: target.col,
                kind: 'precedent',
              }));
            setAuditArrows(arrows);
          }}
          onTraceDependents={() => {
            const origin = parseCellKey(activeDialog.audit.cell);
            if (origin === undefined) return;
            const arrows: AuditArrow[] = activeDialog.audit.dependents
              .filter((ref) => ref.sheet.toLowerCase() === activeDialog.audit.sheet.toLowerCase())
              .map((ref) => ({
                sheetName: activeDialog.audit.sheet,
                fromRow: origin.row,
                fromCol: origin.col,
                toRow: ref.fromRow,
                toCol: ref.fromCol,
                kind: 'dependent',
              }));
            setAuditArrows(arrows);
          }}
        />
      ) : null}
      {activeDialog?.kind === 'rich-text' ? (
        <RichTextDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          cellKey={activeDialog.cellKey}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'scripts' ? (
        <ScriptsDialog
          copy={copy}
          workbook={activeDialog.workbook}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next, msg) => commitWorkbookMutation(next, msg)}
          onRunScript={(wb, code) => runWorkbookScript(wb, code)}
        />
      ) : null}
      {activeDialog?.kind === 'protect-sheet' ? (
        <SheetProtectionDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          selectionRange={activeDialog.selectionRange}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next, protectedNow) => commitWorkbookMutation(next, appCopy.sheetProtectedNotice(protectedNow))}
        />
      ) : null}
      {activeDialog?.kind === 'slicer' ? (
        <SlicerDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next, addedName) =>
            commitWorkbookMutation(next, addedName === undefined ? undefined : appCopy.slicerAddedNotice(addedName))
          }
        />
      ) : null}
      {activeDialog?.kind === 'threaded-comments' ? (
        <ThreadedCommentsDialog
          copy={copy}
          workbook={activeDialog.workbook}
          sheetIndex={activeDialog.sheetIndex}
          initialCell={activeDialog.initialCell}
          onClose={() => setActiveDialog(undefined)}
          onCommit={(next) => commitWorkbookMutation(next)}
        />
      ) : null}
      {activeDialog?.kind === 'password-open' ? (
        <PasswordDialog
          copy={copy}
          mode="open"
          fileName={activeDialog.file.name}
          {...(activeDialog.errorMessage === undefined ? {} : { errorMessage: activeDialog.errorMessage })}
          onCancel={() => setActiveDialog(undefined)}
          onSubmit={(password) => {
            void loadFile(activeDialog.file, password).catch((err) => {
              setActiveDialog(undefined);
              setNotice(`${copy.openFailed} : ${messageOf(err)}`);
            });
          }}
        />
      ) : null}
      {activeDialog?.kind === 'password-save' ? (
        <PasswordDialog
          copy={copy}
          mode="save"
          fileName={documentName}
          onCancel={() => setActiveDialog(undefined)}
          onSubmit={(password) => {
            setActiveDialog(undefined);
            void saveEncrypted(password);
          }}
        />
      ) : null}
    </>
  );
}

/**
 * Extracts the file name from a path.
 *
 * @param path Absolute path.
 * @returns The last segment, or the path itself when it has none.
 */
function baseName(path: string): string {
  const separator = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'));
  return separator < 0 ? path : path.slice(separator + 1);
}

/**
 * Renders an unknown thrown value as a message.
 *
 * @param error Value thrown by a failed operation.
 * @returns A message suitable for the user.
 */
/**
 * Builds the document the model check puts through the grid.
 *
 * One of everything the model carries, and the two things the grid cannot show
 * (a pattern fill, a diagonal edge, an indent) among them: this is what an
 * ordinary save is made of, seen through the interface rather than through the
 * conversion alone.
 *
 * @returns The workbook.
 */
function richWorkbook(): WorkbookModel {
  const workbook = createEmptyWorkbook({ firstSheetName: 'Une' });
  const sheet = workbook.sheets[0]!;
  setCellValue(sheet, 'A1', 'texte');
  setCellValue(sheet, 'A2', 1250.5);
  setCellValue(sheet, 'B2', true);
  // A real formula, with the value Excel would have cached beside it: typing a
  // string that starts with `=` would make this a *text* cell, and the check
  // would claim to cover a formula it never held.
  setFormula(sheet, 'C2', 'A2*2');
  sheet.cells.get('C2')!.v = 2501;
  const richStyle = internStyle(workbook.styles, {
    font: { name: 'Arial', size: 12, bold: true, italic: true, color: 'FF102030' },
    fill: { pattern: 'darkGray', fgColor: 'FF808080', bgColor: 'FFFFFFFF' },
    border: { top: { style: 'dashed' }, diagonal: { style: 'thin' }, diagonalUp: true },
    alignment: {
      horizontal: 'center',
      vertical: 'middle',
      wrapText: true,
      textRotation: 45,
      indent: 2,
      shrinkToFit: true,
    },
    numFmt: '#,##0.00',
  });
  sheet.merges.push(parseRange('C1:D1')!);
  sheet.panes = { frozenRows: 1, frozenCols: 1 };
  sheet.hiddenRows.add(3);
  sheet.hiddenCols.add(4);
  sheet.rowLevels.set(5, 1);
  sheet.colLevels.set(2, 2);
  // Sizes the grid can only state in whole pixels: an awkward height next to a
  // round one, and the same for widths, so that the comparison exercises its
  // rounding tolerance rather than stepping over it. The hidden row and column
  // carry a size too: hiding one is not a reason to forget how tall it was.
  sheet.rowHeights.set(3, 30);
  sheet.rowHeights.set(6, 17.25);
  sheet.colWidths.set(1, 9.43);
  sheet.colWidths.set(4, 22.5);
  sheet.defaultRowHeight = 18.5;
  sheet.defaultColWidth = 9.14;
  sheet.autoFilter = parseRange('A1:D4')!;
  sheet.tabColor = 'FFFF0000';
  sheet.preservedElements.set('sheetProtection', ['<sheetProtection sheet="1"/>']);
  sheet.preservedViewAttributes = new Map([['showRuler', '0']]);
  sheet.selections = [{ activeCell: 'C7', sqref: 'C7' }];
  sheet.showGridLines = false;
  sheet.zoomScale = 150;
  sheet.rightToLeft = true;
  sheet.showZeros = false;
  sheet.showFormulas = false;
  sheet.showRowColHeaders = true;
  sheet.viewMode = 'pageLayout';
  sheet.zoomScaleNormal = 120;
  sheet.zeroHeight = false;
  sheet.baseColWidth = 10;
  sheet.customHeight = true;
  sheet.thickTop = true;
  sheet.thickBottom = false;

  // The second sheet is the one the workbook opens on, and its first cell carries
  // the rich style: the edit below lands there, which is what the retention rule
  // exists for — a cell the grid cannot show in full being typed into.
  const second = addSheet(workbook, 'Deux');
  setCellValue(second, 'A1', 1);
  second.cells.get('A1')!.s = richStyle;
  second.splitPanes = { x: 2000, y: 1200, topLeftCell: 'C4', activePane: 'bottomRight' };
  second.rowHeights.set(2, 24);
  second.colWidths.set(0, 14.5);

  workbook.dateSystem = '1904';
  workbook.activeSheet = 1;
  workbook.definedNames.push({ name: 'Zone', refersTo: "'Une'!$A$1:$A$2" });
  workbook.props = { creator: 'CellForge' };
  workbook.preservedParts.set('xl/charts/chart1.xml', new TextEncoder().encode('<c:chartSpace/>'));
  workbook.preservedWorkbookElements.set('pivotCaches', ['<pivotCaches/>']);
  workbook.preservedWorkbookRelationships = [
    { element: '<pivotCache r:id="rId9"/>', partName: 'xl/pivotCache/pivotCacheDefinition1.xml', external: false },
  ];
  return workbook;
}

/** How much of a document there is, which is all a smoke test needs to know. */
interface DocumentSize {
  readonly sheets: number;
  readonly cells: number;
}

/**
 * Measures a document without describing its contents.
 *
 * @param model Workbook to measure.
 * @returns The number of sheets and of filled cells.
 */
function sizeOf(model: WorkbookModel): DocumentSize {
  return {
    sheets: model.sheets.length,
    cells: model.sheets.reduce((total, sheet) => total + sheet.cells.size, 0),
  };
}

/**
 * Renders a document size the way both smoke checks report it.
 *
 * @param size Measurement to render.
 * @returns A line the smoke script parses, and compares across two launches.
 */
function describeSize(size: DocumentSize): string {
  return `${size.sheets} sheet(s), ${size.cells} cell(s)`;
}

function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
