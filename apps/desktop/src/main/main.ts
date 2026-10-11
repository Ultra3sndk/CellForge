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
  type DiscardChoice,
  type DocumentState,
  type ImportedText,
  type MenuCommand,
  type OpenedFile,
  type SaveFileRequest,
  type SaveFileResult,
  type SaveTextRequest,
} from '../shared/ipc.cjs';
import { readFileBytes, readTextFile, writeFileAtomic, writeTextFile } from './files.js';
import { installApplicationMenu } from './menu.js';
import {
  listRecentFiles,
  rememberRecentFile,
  rememberWindowBounds,
  storedWindowBounds,
} from './preferences.js';

const currentDirectory = path.dirname(fileURLToPath(import.meta.url));
const preloadPath = path.join(currentDirectory, '..', 'preload', 'preload.cjs');
const rendererEntry = path.join(currentDirectory, '..', 'renderer', 'index.html');
const developmentServerUrl = process.env.CELLFORGE_RENDERER_URL;
const smokeTest = process.argv.includes('--smoke-test');

/** Window background, painted before the first frame so no white flash appears. */
const WINDOW_BACKGROUND = '#f6f7f9';

/** How long the window must stay still before its geometry is written down. */
const BOUNDS_SAVE_DELAY_MS = 500;

/** How long the smoke test waits for the user interface before failing. */
const SMOKE_TEST_TIMEOUT_MS = Number.parseInt(process.env.CELLFORGE_SMOKE_TIMEOUT_MS ?? '', 10) || 60_000;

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
function sendCommand(command: MenuCommand): void {
  mainWindow?.webContents.send(IPC.command, command);
}

/**
 * Reads a workbook and remembers it in the recent-files list.
 *
 * @param filePath Path to read.
 * @returns The workbook bytes and identity.
 * @throws Error when the file cannot be read.
 */
async function openWorkbook(filePath: string): Promise<OpenedFile> {
  const bytes = await readFileBytes(filePath);
  await rememberRecentFile(filePath);
  return { path: filePath, name: path.basename(filePath), bytes };
}

/**
 * Asks the renderer to open a workbook the system handed to the application.
 *
 * @param filePath Path to open.
 */
function requestOpen(filePath: string): void {
  if (mainWindow === undefined) return;
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.focus();
  mainWindow.webContents.send(IPC.openRequest, filePath);
}

/**
 * Registers the IPC handlers the preload bridge calls.
 */
function registerIpc(): void {
  ipcMain.handle(IPC.openFile, async (): Promise<OpenedFile | null> => {
    if (mainWindow === undefined) return null;
    const result = await dialog.showOpenDialog(mainWindow, {
      title: 'Ouvrir un classeur',
      properties: ['openFile'],
      filters: [
        { name: 'Classeurs Excel', extensions: ['xlsx', 'xlsm'] },
        { name: 'Tous les fichiers', extensions: ['*'] },
      ],
    });
    const chosen = result.filePaths[0];
    if (result.canceled || chosen === undefined) return null;
    return openWorkbook(chosen);
  });

  ipcMain.handle(IPC.openPath, async (_event, filePath: string): Promise<OpenedFile> => openWorkbook(filePath));

  ipcMain.handle(IPC.saveFile, async (_event, request: SaveFileRequest): Promise<SaveFileResult> => {
    let target = request.path;
    if (target === undefined) {
      if (mainWindow === undefined) return { canceled: true };
      const result = await dialog.showSaveDialog(mainWindow, {
        title: 'Enregistrer le classeur',
        defaultPath: request.suggestedName,
        filters: [{ name: 'Classeur Excel', extensions: ['xlsx'] }],
      });
      if (result.canceled || result.filePath === undefined) return { canceled: true };
      target = result.filePath;
    }
    await writeFileAtomic(target, request.bytes);
    await rememberRecentFile(target);
    return { canceled: false, path: target };
  });

  ipcMain.handle(IPC.recentFiles, async () => listRecentFiles());

  ipcMain.handle(IPC.importCsv, async (): Promise<ImportedText | null> => {
    if (mainWindow === undefined) return null;
    const result = await dialog.showOpenDialog(mainWindow, {
      title: 'Importer un fichier CSV',
      properties: ['openFile'],
      filters: [
        { name: 'Fichiers CSV', extensions: ['csv', 'txt', 'tsv'] },
        { name: 'Tous les fichiers', extensions: ['*'] },
      ],
    });
    const chosen = result.filePaths[0];
    if (result.canceled || chosen === undefined) return null;
    return { path: chosen, name: path.basename(chosen), text: await readTextFile(chosen) };
  });

  ipcMain.handle(IPC.exportCsv, async (_event, request: SaveTextRequest): Promise<SaveFileResult> => {
    let target = request.path;
    if (target === undefined) {
      if (mainWindow === undefined) return { canceled: true };
      const result = await dialog.showSaveDialog(mainWindow, {
        title: 'Exporter en CSV',
        defaultPath: request.suggestedName,
        filters: [{ name: 'Fichier CSV', extensions: ['csv'] }],
      });
      if (result.canceled || result.filePath === undefined) return { canceled: true };
      target = result.filePath;
    }
    await writeTextFile(target, request.text);
    return { canceled: false, path: target };
  });

  ipcMain.handle(IPC.confirmDiscard, async (_event, name: string): Promise<DiscardChoice> => {
    if (mainWindow === undefined) return 'discard';
    const result = await dialog.showMessageBox(mainWindow, {
      type: 'warning',
      buttons: ['Enregistrer', 'Ne pas enregistrer', 'Annuler'],
      defaultId: 0,
      cancelId: 2,
      message: `Enregistrer les modifications de « ${name} » ?`,
      detail: 'Vos modifications seront perdues si vous ne les enregistrez pas.',
    });
    if (result.response === 0) return 'save';
    if (result.response === 1) return 'discard';
    return 'cancel';
  });

  ipcMain.on(IPC.setDocumentState, (event, state: DocumentState) => {
    // Only the window that owns the document may update it.
    if (mainWindow !== undefined && event.sender !== mainWindow.webContents) return;
    applyDocumentState(state);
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
    sendCommand('close-requested');
  });

  window.on('closed', () => {
    mainWindow = undefined;
  });

  // A spreadsheet must never navigate away from its own user interface, and any
  // external link belongs to the user's browser.
  window.webContents.setWindowOpenHandler(({ url }) => {
    if (url.startsWith('https://') || url.startsWith('http://')) void shell.openExternal(url);
    return { action: 'deny' };
  });
  window.webContents.on('will-navigate', (event) => event.preventDefault());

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
    window.webContents.on('console-message', (...args: unknown[]) => {
      const details = args[1];
      const message =
        typeof details === 'object' && details !== null && 'message' in details
          ? String((details as { message: unknown }).message)
          : String(args[2] ?? '');
      smokeLog(`CELLFORGE_SMOKE_STAGE: renderer console: ${message}`);
    });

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
    sendCommand('close-requested');
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
  });

  app.on('activate', () => {
    if (mainWindow === undefined) void createWindow();
  });

  installApplicationMenu(sendCommand);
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
  smokeLog('CELLFORGE_SMOKE_STAGE: creating the window');
  await createWindow();
  smokeLog('CELLFORGE_SMOKE_STAGE: window created');

  const requested = pathFromArguments();
  if (requested !== undefined) requestOpen(requested);
}
