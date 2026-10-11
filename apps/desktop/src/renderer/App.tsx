/**
 * Application wiring.
 *
 * Connects the preload bridge, the document model, and the grid: open, edit,
 * save, and the menu commands in between. All file access is delegated to the
 * main process; this module never touches the file system.
 */

import { createEmptyWorkbook, type WorkbookModel } from '@cellforge/model';
import { AppShell, copyFor, localeFromLanguages, type GridHandle } from '@cellforge/grid-ui';
import {
  csvToWorkbook,
  readWorkbook,
  sheetNameFrom,
  summarizeLosses,
  workbookToCsv,
  writeWorkbook,
  type CompatibilityReport,
} from '@cellforge/xlsx-io';
import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import type { CellForgeBridge, MenuCommand, OpenedFile } from '../shared/ipc.cjs';

/** Version stamped on documents the application creates. */
const APP_VERSION = '0.1.0';

/**
 * Stand-in used when the page runs outside Electron, such as the bundler's own
 * development server. It keeps the interface renderable and makes the missing
 * capability visible instead of silent.
 */
const DETACHED_BRIDGE: CellForgeBridge = {
  openFile: async () => {
    window.alert("L'accès aux fichiers n'est disponible que dans l'application.");
    return null;
  },
  openPath: async (path) => {
    throw new Error(`Cannot open ${path} outside the desktop application`);
  },
  saveFile: async () => ({ canceled: true }),
  importCsv: async () => {
    window.alert("L'accès aux fichiers n'est disponible que dans l'application.");
    return null;
  },
  exportCsv: async () => ({ canceled: true }),
  recentFiles: async () => [],
  confirmDiscard: async () => 'cancel',
  setDocumentState: () => undefined,
  closeWindow: () => undefined,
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

  const [documentPath, setDocumentPath] = useState<string | undefined>(undefined);
  const [dirty, setDirty] = useState(false);
  const [warning, setWarning] = useState<string[]>([]);
  const [notice, setNotice] = useState<string | undefined>(undefined);

  const handleRef = useRef<GridHandle | undefined>(undefined);
  const dirtyRef = useRef(false);
  const pathRef = useRef<string | undefined>(undefined);

  const documentName = documentPath === undefined ? copy.untitled : baseName(documentPath);

  // The window title and the macOS close proxy follow the reported state.
  useEffect(() => {
    bridge.setDocumentState({ ...(documentPath === undefined ? {} : { path: documentPath }), dirty });
  }, [bridge, documentPath, dirty]);

  const applyModel = useCallback(
    (model: WorkbookModel, report: CompatibilityReport | undefined, path: string | undefined) => {
      handleRef.current?.loadWorkbook(model);
      pathRef.current = path;
      setDocumentPath(path);
      dirtyRef.current = false;
      setDirty(false);
      setWarning(report === undefined ? [] : summarizeLosses(report));
      setNotice(undefined);
    },
    [],
  );

  const loadFile = useCallback(
    async (file: OpenedFile) => {
      const { model, report } = await readWorkbook(file.bytes, { id: `workbook-${file.path}` });
      applyModel(model, report, file.path);
    },
    [applyModel],
  );

  const openByPath = useCallback(
    async (path: string) => {
      try {
        await loadFile(await bridge.openPath(path));
      } catch (error) {
        setNotice(`${copy.openFailed} : ${messageOf(error)}`);
      }
    },
    [bridge, copy, loadFile],
  );

  const newWorkbook = useCallback(() => {
    applyModel(createEmptyWorkbook({ firstSheetName: copy.defaultSheetName }), undefined, undefined);
  }, [applyModel, copy.defaultSheetName]);

  const save = useCallback(
    async (saveAs: boolean): Promise<boolean> => {
      const model = handleRef.current?.readWorkbook();
      if (model === undefined) return false;
      const report: CompatibilityReport = { preserved: [], degraded: [], dropped: [], parts: [] };
      try {
        const bytes = await writeWorkbook(model, { report });
        const result = await bridge.saveFile({
          ...(saveAs || pathRef.current === undefined ? {} : { path: pathRef.current }),
          suggestedName: documentName.endsWith('.xlsx') ? documentName : `${documentName}.xlsx`,
          bytes,
        });
        if (result.canceled || result.path === undefined) return false;
        pathRef.current = result.path;
        setDocumentPath(result.path);
        // The bytes reached their file, so the grid may forget it is modified.
        handleRef.current?.markSaved();
        dirtyRef.current = false;
        setDirty(false);
        setWarning(summarizeLosses(report));
        setNotice(undefined);
        return true;
      } catch (error) {
        setNotice(`${copy.saveFailed} : ${messageOf(error)}`);
        return false;
      }
    },
    [bridge, copy.saveFailed, documentName],
  );

  const closeRequested = useCallback(async () => {
    if (!dirtyRef.current) {
      bridge.closeWindow();
      return;
    }
    const choice = await bridge.confirmDiscard(documentName);
    if (choice === 'cancel') return;
    if (choice === 'save' && !(await save(false))) return;
    dirtyRef.current = false;
    bridge.closeWindow();
  }, [bridge, documentName, save]);

  const open = useCallback(async () => {
    if (dirtyRef.current) {
      const choice = await bridge.confirmDiscard(documentName);
      if (choice === 'cancel') return;
      if (choice === 'save' && !(await save(false))) return;
    }
    try {
      const file = await bridge.openFile();
      if (file !== null) await loadFile(file);
    } catch (error) {
      setNotice(`${copy.openFailed} : ${messageOf(error)}`);
    }
  }, [bridge, copy.openFailed, documentName, loadFile, save]);

  const importCsv = useCallback(async () => {
    if (dirtyRef.current) {
      const choice = await bridge.confirmDiscard(documentName);
      if (choice === 'cancel') return;
      if (choice === 'save' && !(await save(false))) return;
    }
    try {
      const file = await bridge.importCsv();
      if (file === null) return;
      const model = csvToWorkbook(file.text, {
        sheetName: sheetNameFrom(baseName(file.name).replace(/\.(csv|txt|tsv)$/i, '')),
        id: `workbook-${file.path}`,
      });
      // A CSV is not a workbook: the document stays untitled until it is saved
      // as one, so the import can never overwrite the file it came from.
      applyModel(model, undefined, undefined);
      setNotice(`${copy.csvImported} ${file.name} — ${model.sheets[0]?.cells.size ?? 0} cellules`);
    } catch (error) {
      setNotice(`${copy.csvImportFailed} : ${messageOf(error)}`);
    }
  }, [applyModel, bridge, copy, documentName, save]);

  const exportCsv = useCallback(async () => {
    const model = handleRef.current?.readWorkbook();
    if (model === undefined) return;
    try {
      const exported = workbookToCsv(model);
      if (exported.text === '') {
        setNotice(copy.csvEmptySheet);
        return;
      }
      const result = await bridge.exportCsv({
        suggestedName: documentName.replace(/\.xlsx?$/i, '') + '.csv',
        text: exported.text,
      });
      if (result.canceled || result.path === undefined) return;
      const loss = exported.unresolved.length === 0 ? '' : ` — ${copy.csvUnresolved} : ${exported.unresolved.join(', ')}`;
      setNotice(`${copy.csvExported} ${baseName(result.path)}${loss}`);
    } catch (error) {
      setNotice(`${copy.csvExportFailed} : ${messageOf(error)}`);
    }
  }, [bridge, copy, documentName]);

  const runCommand = useCallback(
    (command: MenuCommand) => {
      switch (command) {
        case 'new':
          newWorkbook();
          return;
        case 'open':
          void open();
          return;
        case 'save':
          void save(false);
          return;
        case 'save-as':
          void save(true);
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
        case 'find':
          setNotice('La recherche arrive avec la prochaine étape.');
          return;
        default:
          return;
      }
    },
    [closeRequested, exportCsv, importCsv, newWorkbook, open, save],
  );

  useEffect(() => bridge.onCommand(runCommand), [bridge, runCommand]);
  useEffect(() => bridge.onOpenRequested((path) => void openByPath(path)), [bridge, openByPath]);

  const onGridReady = useCallback((handle: GridHandle) => {
    handleRef.current = handle;
  }, []);

  const onDirtyChange = useCallback((next: boolean) => {
    dirtyRef.current = next;
    setDirty(next);
  }, []);

  return (
    <AppShell
      locale={locale}
      appVersion={APP_VERSION}
      documentName={documentName}
      dirty={dirty}
      {...(warning.length === 0 ? {} : { warning })}
      {...(notice === undefined ? {} : { notice })}
      onDismissNotice={() => setNotice(undefined)}
      onGridReady={onGridReady}
      onOpen={() => void open()}
      onSave={() => void save(false)}
      onSaveAs={() => void save(true)}
      onNew={newWorkbook}
      onImportCsv={() => void importCsv()}
      onExportCsv={() => void exportCsv()}
      onDirtyChange={onDirtyChange}
    />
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
function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
