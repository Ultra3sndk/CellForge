/**
 * Main process.
 *
 * Owns the window, the application menu, and every access to the file system.
 * The renderer runs sandboxed with no Node access, so this process is the only
 * place that reads or writes a workbook, which keeps the attack surface of a
 * document-oriented application small.
 *
 * Command-line flags:
 * - `--smoke-test` loads the window, waits for the user interface to report
 *   itself ready, prints `CELLFORGE_SMOKE_OK`, and exits. Continuous integration
 *   uses it to prove the packaged application starts on each platform.
 * - `CELLFORGE_RENDERER_URL` points the window at the Vite development server.
 * - `CELLFORGE_USER_DATA` redirects the profile directory, which lets tests run
 *   without touching the real one.
 */

import path from 'node:path';
import { appendFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { BrowserWindow, app, dialog, ipcMain, shell } from 'electron';

import {
  IPC,
  type AutosaveRequest,
  type DiscardChoice,
  type DocumentState,
  type ImportedText,
  type CommandMessage,
  type OpenedFile,
  type RecoveredDocument,
  type SaveFileRequest,
  type SaveFileResult,
  type SaveTextRequest,
} from '../shared/ipc.cjs';
import { allowPath, allowPaths, requireAllowedPath } from './allowed-paths.js';
import { installAutoUpdate } from './auto-update.js';
import { allowedExternalUrl } from './external-url.js';
import { readFileBytes, readTextFile, writeFileAtomic, writeTextFile } from './files.js';
import { requireIpcBytes, requireIpcText } from './ipc-limits.js';
import { installApplicationMenu } from './menu.js';
import { dialogCopyFor, discardButtons, discardChoiceFrom, DISCARD_CHOICES } from './dialog-copy.js';
import { menuLocaleFromTag, type MenuLocale } from './menu-template.js';
import {
  listRecentFiles,
  rememberRecentFile,
  rememberWindowBounds,
  storedWindowBounds,
} from './preferences.js';
import { clearRecovery, readRecovery, writeRecovery } from './recovery.js';

const currentDirectory = path.dirname(fileURLToPath(import.meta.url));
const preloadPath = path.join(currentDirectory, '..', 'preload', 'preload.cjs');
const rendererEntry = path.join(currentDirectory, '..', 'renderer', 'index.html');
const developmentServerUrl = process.env.CELLFORGE_RENDERER_URL;
const smokeTest = process.argv.includes('--smoke-test');

/**
 * Interval the autosave check asks the interface to use.
 *
 * The timer waits twenty seconds between copies, which is right for a person
 * editing and hopeless for a check that has to watch one be written.
 */
const AUTOSAVE_CHECK_INTERVAL_MS = 500;

/**
 * Check a launch is asked to run in the interface.
 *
 * The renderer owns the writer and the document, so these checks have to run
 * there; the main process only hands over the arguments and records what they
 * report. There is one per launch, which is why this is a single value.
 */
const smokeCheck: CommandMessage | undefined = (() => {
  const roundTrip = process.argv.find((argument) => argument.startsWith('--smoke-roundtrip='));
  if (roundTrip !== undefined) {
    const filePath = path.resolve(roundTrip.slice('--smoke-roundtrip='.length));
    allowPath(filePath);
    return { command: 'check-roundtrip', path: filePath };
  }
  if (process.argv.includes('--smoke-autosave')) {
    return { command: 'check-autosave', intervalMs: AUTOSAVE_CHECK_INTERVAL_MS };
  }
  if (process.argv.includes('--smoke-find')) return { command: 'check-find' };
  const openFile = process.argv.find((argument) => argument.startsWith('--smoke-open='));
  if (openFile !== undefined) {
    const filePath = path.resolve(openFile.slice('--smoke-open='.length));
    allowPath(filePath);
    return { command: 'check-open', path: filePath };
  }
  return process.argv.includes('--smoke-model') ? { command: 'check-model' } : undefined;
})();

/** Window background, painted before the first frame so no white flash appears. */
const WINDOW_BACKGROUND = '#f6f7f9';

/** How long the window must stay still before its geometry is written down. */
const BOUNDS_SAVE_DELAY_MS = 500;

/** How long the smoke test waits for the user interface before failing. */
const SMOKE_TEST_TIMEOUT_MS = Number.parseInt(process.env.CELLFORGE_SMOKE_TIMEOUT_MS ?? '', 10) || 60_000;

/**
 * Directory holding the recovery journal.
 *
 * It lives with the preferences rather than beside the document, which may be on
 * a read-only share or a disk that has been unplugged.
 *
 * @returns Absolute path inside the Electron user-data directory.
 */
function recoveryDirectory(): string {
  return path.join(app.getPath('userData'), 'recovery');
}

/**
 * File the smoke test appends its progress to.
 *
 * Windows Electron binaries are built for the graphical subsystem, so their
 * console output never reaches a parent process; a file is the only reliable
 * evidence of how far startup got, on a developer machine as well as in CI.
 */
const smokeLogPath = process.env.CELLFORGE_SMOKE_LOG;

/**
 * Records a startup stage for the smoke test.
 *
 * @param message Stage description.
 */
function smokeLog(message: string): void {
  console.log(message);
  if (smokeLogPath === undefined) return;
  try {
    appendFileSync(smokeLogPath, `${new Date().toISOString()} ${message}\n`);
  } catch {
    // Diagnostics must never be the reason startup fails.
  }
}

smokeLog('CELLFORGE_SMOKE_STAGE: main module loaded');

let mainWindow: BrowserWindow | undefined;
let documentState: DocumentState = { dirty: false };
let allowClose = false;
let quitRequested = false;

/** Whether a smoke check has already been asked for. */
let smokeCheckRequested = false;
let smokeTestTimer: NodeJS.Timeout | undefined;

if (process.env.CELLFORGE_USER_DATA !== undefined) {
  app.setPath('userData', process.env.CELLFORGE_USER_DATA);
  app.setPath('sessionData', path.join(process.env.CELLFORGE_USER_DATA, 'session'));
}

/**
 * Applies the document state reported by the renderer to the window.
 *
 * @param state Path and modification flag of the document being edited.
 */
function applyDocumentState(state: DocumentState): void {
  documentState = state;
  if (mainWindow === undefined) return;
  const name = state.path === undefined ? 'Sans titre' : path.basename(state.path);
  mainWindow.setTitle(`${state.dirty ? '• ' : ''}${name} — CellForge`);
  if (process.platform === 'darwin') {
    mainWindow.setDocumentEdited(state.dirty);
    if (state.path === undefined) mainWindow.setRepresentedFilename('');
    else mainWindow.setRepresentedFilename(state.path);
  }
}

/**
 * Sends a menu command to the renderer.
 *
 * @param command Command to deliver.
 */
function sendCommand(message: CommandMessage): void {
  mainWindow?.webContents.send(IPC.command, message);
}

/**
 * Rebuilds the application menu so the recent-files list is current.
 *
 * A menu is a snapshot: entries added after `Menu.setApplicationMenu` never
 * appear, so the whole menu is reinstalled whenever the list changes.
 */
/**
 * Locale the application's own chrome is rendered in.
 *
 * Read once, from the system: the menu and the native dialogs are objects the
 * system draws, and the locale they should follow is the one the system states.
 * It is the same rule the interface uses in the window, which reads the languages
 * the browser reports — `app.getLocale()` here, `navigator.languages` there, and
 * the same default of French for anything else.
 */
let appLocale: MenuLocale = 'fr';

async function refreshMenu(): Promise<void> {
  const recent = await listRecentFiles();
  // Recent entries are paths this process already recorded; the menu opens them
  // through `openPath`, which refuses anything outside the allowlist.
  allowPaths(recent.map((file) => file.path));
  installApplicationMenu(sendCommand, recent, appLocale);
}

/**
 * Reads a workbook and remembers it in the recent-files list.
 *
 * @param filePath Path to read.
 * @returns The workbook bytes and identity.
 * @throws Error when the file cannot be read.
 */
async function openWorkbook(filePath: string): Promise<OpenedFile> {
  const allowed = allowPath(filePath);
  if (allowed === undefined) throw new Error('Path rejected: expected an absolute filesystem path');
  const bytes = requireIpcBytes(await readFileBytes(allowed));
  await rememberRecentFile(allowed);
  await refreshMenu();
  return { path: allowed, name: path.basename(allowed), bytes };
}

/**
 * Asks the renderer to open a workbook the system handed to the application.
 *
 * @param filePath Path to open.
 */
function requestOpen(filePath: string): void {
  const allowed = allowPath(filePath);
  if (allowed === undefined || mainWindow === undefined) return;
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.focus();
  mainWindow.webContents.send(IPC.openRequest, allowed);
}

/**
 * Registers the IPC handlers the preload bridge calls.
 */
function registerIpc(): void {
  ipcMain.handle(IPC.openFile, async (): Promise<OpenedFile | null> => {
    if (mainWindow === undefined) return null;
    const copy = dialogCopyFor(appLocale);
    const result = await dialog.showOpenDialog(mainWindow, {
      title: copy.openWorkbookTitle,
      properties: ['openFile'],
      filters: [
        { name: copy.workbookFilter, extensions: ['xlsx', 'xlsm'] },
        { name: copy.allFilesFilter, extensions: ['*'] },
      ],
    });
    const chosen = result.filePaths[0];
    if (result.canceled || chosen === undefined) return null;
    return openWorkbook(chosen);
  });

  ipcMain.handle(IPC.openPath, async (_event, filePath: unknown): Promise<OpenedFile> =>
    openWorkbook(requireAllowedPath(filePath)),
  );

  ipcMain.handle(IPC.saveFile, async (_event, request: SaveFileRequest): Promise<SaveFileResult> => {
    const bytes = requireIpcBytes(request?.bytes);
    let target = request.path;
    if (target === undefined) {
      if (mainWindow === undefined) return { canceled: true };
      const copy = dialogCopyFor(appLocale);
      const result = await dialog.showSaveDialog(mainWindow, {
        title: copy.saveWorkbookTitle,
        defaultPath: request.suggestedName,
        filters: [{ name: copy.saveWorkbookAsFilter, extensions: ['xlsx'] }],
      });
      if (result.canceled || result.filePath === undefined) return { canceled: true };
      target = allowPath(result.filePath);
      if (target === undefined) return { canceled: true };
    } else {
      target = requireAllowedPath(target);
    }
    await writeFileAtomic(target, bytes);
    await rememberRecentFile(target);
    await refreshMenu();
    return { canceled: false, path: target };
  });

  ipcMain.handle(IPC.recentFiles, async () => {
    const recent = await listRecentFiles();
    allowPaths(recent.map((file) => file.path));
    return recent;
  });

  ipcMain.handle(IPC.autosave, async (_event, request: AutosaveRequest): Promise<void> => {
    // A recovery copy is a safety net, not a requirement: a profile directory
    // that cannot be written must not interrupt the editing it protects.
    try {
      const bytes = requireIpcBytes(request?.bytes);
      await writeRecovery(recoveryDirectory(), { ...request, bytes });
    } catch (error) {
      console.warn(`Autosave failed: ${error instanceof Error ? error.message : String(error)}`);
    }
  });

  ipcMain.handle(IPC.recoverDocument, async (): Promise<RecoveredDocument | null> => {
    const recovered = await readRecovery(recoveryDirectory());
    if (recovered === undefined) return null;
    // Recorded even outside a smoke run: when a user reports that a crash lost
    // work, the first question is whether a journal was there to find.
    smokeLog(`CELLFORGE_RECOVERY_FOUND: ${recovered.entry.name}`);
    return {
      name: recovered.entry.name,
      savedAt: recovered.entry.savedAt,
      bytes: recovered.bytes,
      ...(recovered.entry.documentPath === undefined ? {} : { documentPath: recovered.entry.documentPath }),
    };
  });

  ipcMain.handle(IPC.discardRecovery, async (): Promise<void> => {
    await clearRecovery(recoveryDirectory());
  });

  ipcMain.handle(IPC.importCsv, async (): Promise<ImportedText | null> => {
    if (mainWindow === undefined) return null;
    const copy = dialogCopyFor(appLocale);
    const result = await dialog.showOpenDialog(mainWindow, {
      title: copy.importCsvTitle,
      properties: ['openFile'],
      filters: [
        { name: copy.csvFilesFilter, extensions: ['csv', 'txt', 'tsv'] },
        { name: copy.allFilesFilter, extensions: ['*'] },
      ],
    });
    const chosen = result.filePaths[0];
    if (result.canceled || chosen === undefined) return null;
    const allowed = allowPath(chosen);
    if (allowed === undefined) return null;
    return { path: allowed, name: path.basename(allowed), text: await readTextFile(allowed) };
  });

  ipcMain.handle(IPC.exportCsv, async (_event, request: SaveTextRequest): Promise<SaveFileResult> => {
    const text = requireIpcText(request?.text);
    let target = request.path;
    if (target === undefined) {
      if (mainWindow === undefined) return { canceled: true };
      const copy = dialogCopyFor(appLocale);
      const result = await dialog.showSaveDialog(mainWindow, {
        title: copy.exportCsvTitle,
        defaultPath: request.suggestedName,
        filters: [{ name: copy.csvFilter, extensions: ['csv'] }],
      });
      if (result.canceled || result.filePath === undefined) return { canceled: true };
      target = allowPath(result.filePath);
      if (target === undefined) return { canceled: true };
    } else {
      target = requireAllowedPath(target);
    }
    await writeTextFile(target, text);
    return { canceled: false, path: target };
  });

  ipcMain.handle(IPC.confirmDiscard, async (_event, name: string): Promise<DiscardChoice> => {
    if (mainWindow === undefined) return 'discard';
    const copy = dialogCopyFor(appLocale);
    const result = await dialog.showMessageBox(mainWindow, {
      type: 'warning',
      buttons: discardButtons(appLocale),
      // The buttons and the reading of the answer both come from the same list:
      // Electron answers with an index, and an index means what the list says it
      // means.
      defaultId: DISCARD_CHOICES.indexOf('save'),
      cancelId: DISCARD_CHOICES.indexOf('cancel'),
      message: copy.discardMessage(name),
      detail: copy.discardDetail,
    });
    return discardChoiceFrom(result.response);
  });

  ipcMain.on(IPC.setDocumentState, (event, state: DocumentState) => {
    // Only the window that owns the document may update it.
    if (mainWindow !== undefined && event.sender !== mainWindow.webContents) return;
    applyDocumentState(state);
    // The first report means the interface is mounted and its command listener is
    // installed. Sending a check before that would push it into the void — which
    // is exactly what happened when it was sent on document load.
    if (smokeCheck !== undefined && !smokeCheckRequested) {
      smokeCheckRequested = true;
      sendCommand(smokeCheck);
    }
    if (smokeTest && smokeTestTimer !== undefined) {
      clearTimeout(smokeTestTimer);
      smokeTestTimer = undefined;
      smokeLog('CELLFORGE_SMOKE_OK');
      app.exit(0);
    }
  });

  ipcMain.on(IPC.closeWindow, () => {
    allowClose = true;
    if (quitRequested) app.quit();
    else mainWindow?.close();
  });
}

/**
 * Creates the application window.
 */
async function createWindow(): Promise<void> {
  const bounds = await storedWindowBounds();
  const window = new BrowserWindow({
    width: bounds?.width ?? 1280,
    height: bounds?.height ?? 820,
    ...(bounds?.x !== undefined && bounds.y !== undefined ? { x: bounds.x, y: bounds.y } : {}),
    minWidth: 900,
    minHeight: 600,
    backgroundColor: WINDOW_BACKGROUND,
    show: false,
    title: 'CellForge',
    webPreferences: {
      preload: preloadPath,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
      // Default is already true; set explicitly so a future Electron change cannot
      // silently weaken the renderer boundary this process relies on.
      webSecurity: true,
      spellcheck: false,
    },
  });
  mainWindow = window;

  window.once('ready-to-show', () => window.show());

  // A window being dragged or resized emits an event per pixel. Saving the
  // geometry on each one writes the preferences file hundreds of times a second,
  // so the write happens once the movement has settled.
  let boundsTimer: NodeJS.Timeout | undefined;
  const rememberBoundsSoon = (): void => {
    if (window.isMaximized() || window.isFullScreen()) return;
    if (boundsTimer !== undefined) clearTimeout(boundsTimer);
    boundsTimer = setTimeout(() => {
      boundsTimer = undefined;
      if (window.isDestroyed()) return;
      const { width, height, x, y } = window.getBounds();
      void rememberWindowBounds({ width, height, x, y });
    }, BOUNDS_SAVE_DELAY_MS);
  };
  window.on('resize', rememberBoundsSoon);
  window.on('move', rememberBoundsSoon);

  window.on('close', (event) => {
    if (boundsTimer !== undefined) clearTimeout(boundsTimer);
    if (allowClose || !documentState.dirty) return;
    event.preventDefault();
    sendCommand({ command: 'close-requested' });
  });

  window.on('closed', () => {
    mainWindow = undefined;
  });

  // A spreadsheet must never navigate away from its own user interface, and any
  // external link belongs to the user's browser — after the URL policy accepts it.
  window.webContents.setWindowOpenHandler(({ url }) => {
    const allowed = allowedExternalUrl(url);
    if (allowed !== undefined) void shell.openExternal(allowed);
    return { action: 'deny' };
  });
  window.webContents.on('will-navigate', (event) => event.preventDefault());

  if (smokeCheck !== undefined) {
    // Diagnostics for these runs only: without `--smoke-test`, a load failure
    // would otherwise leave no trace at all.
    window.webContents.on('did-fail-load', (_event, code, description, url) =>
      smokeLog(`CELLFORGE_SMOKE_STAGE: smoke check load failed (${code}) ${description} ${url}`),
    );
    window.webContents.on('render-process-gone', (_event, details) =>
      smokeLog(`CELLFORGE_SMOKE_STAGE: smoke check renderer gone (${details.reason})`),
    );
  }

  // Forwarded whenever a log is being written, not only under `--smoke-test`: the
  // round-trip check runs without that flag — it exits before a round trip could
  // finish — and the console is the only channel the sandboxed interface has to
  // report what it found.
  window.webContents.on('console-message', (...args: unknown[]) => {
    const details = args[1];
    const message =
      typeof details === 'object' && details !== null && 'message' in details
        ? String((details as { message: unknown }).message)
        : String(args[2] ?? '');
    smokeLog(`CELLFORGE_SMOKE_STAGE: renderer console: ${message}`);
  });

  if (smokeTest) {
    // When the smoke test fails, these lines are the only evidence of how far the
    // window got, so every stage is reported rather than only the failure.
    window.webContents.on('did-finish-load', () => smokeLog('CELLFORGE_SMOKE_STAGE: document loaded'));
    window.webContents.on('did-fail-load', (_event, code, description, url) =>
      smokeLog(`CELLFORGE_SMOKE_STAGE: load failed (${code}) ${description} ${url}`),
    );
    window.webContents.on('render-process-gone', (_event, details) =>
      smokeLog(`CELLFORGE_SMOKE_STAGE: renderer gone (${details.reason})`),
    );

    smokeTestTimer = setTimeout(() => {
      smokeLog('CELLFORGE_SMOKE_TIMEOUT: the user interface never reported itself ready');
      app.exit(1);
    }, SMOKE_TEST_TIMEOUT_MS);
  }

  if (developmentServerUrl !== undefined) await window.loadURL(developmentServerUrl);
  else await window.loadFile(rendererEntry);
}

/**
 * Returns the workbook path passed on the command line, if any.
 *
 * @returns Absolute path, or `undefined` when the application was launched bare.
 */
function pathFromArguments(): string | undefined {
  const candidate = process.argv
    .slice(1)
    .find((argument) => !argument.startsWith('-') && /\.(xlsx|xlsm)$/i.test(argument));
  return candidate === undefined ? undefined : path.resolve(candidate);
}

if (!app.requestSingleInstanceLock()) {
  smokeLog('CELLFORGE_SMOKE_STAGE: another instance already owns the application');
  app.quit();
} else {
  smokeLog('CELLFORGE_SMOKE_STAGE: single instance lock acquired');
  app.on('second-instance', (_event, argv) => {
    const requested = argv.find((argument) => /\.(xlsx|xlsm)$/i.test(argument));
    if (requested === undefined) {
      if (mainWindow === undefined) return;
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
      return;
    }
    requestOpen(path.resolve(requested));
  });

  app.on('before-quit', (event) => {
    quitRequested = true;
    if (allowClose || mainWindow === undefined || !documentState.dirty) return;
    event.preventDefault();
    sendCommand({ command: 'close-requested' });
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
  });

  app.on('activate', () => {
    if (mainWindow === undefined) void createWindow();
  });

  await refreshMenu();
  registerIpc();
  void start();
}

/**
 * Waits for the application to be ready, then opens the window.
 *
 * This deliberately is not a top-level `await`: Electron signals readiness only
 * after the main module finishes evaluating, so awaiting `app.whenReady()` at
 * module scope deadlocks the process and the window never appears. The smoke test
 * reports exactly that symptom when this regresses.
 */
async function start(): Promise<void> {
  smokeLog('CELLFORGE_SMOKE_STAGE: waiting for the application to be ready');
  await app.whenReady();
  appLocale = menuLocaleFromTag(app.getLocale());
  // No-op unless CELLFORGE_AUTO_UPDATE=1; unsigned private builds have no feed.
  installAutoUpdate();
  smokeLog('CELLFORGE_SMOKE_STAGE: creating the window');
  await createWindow();
  smokeLog('CELLFORGE_SMOKE_STAGE: window created');

  const requested = pathFromArguments();
  if (requested !== undefined) requestOpen(requested);
}
