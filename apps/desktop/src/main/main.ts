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

import { BrowserWindow, app, dialog, ipcMain, screen, shell } from 'electron';

import {
  IPC,
  type CommandMessage,
  type DiscardChoice,
  type DocumentState,
  type ImportedText,
  type OpenedFile,
  type PickedImage,
  type RecoveredDocument,
  type SaveFileResult,
  type UpdateStatus,
} from '../shared/ipc.cjs';
import {
  allowPath,
  allowReadPath,
  allowReadPaths,
  allowWritePath,
  isMacroWorkbookPath,
  isPathAllowed,
  normalizeAllowedPath,
  requireReadablePath,
  requireWritablePath,
} from './allowed-paths.js';
import {
  CHECK_INTERVAL_MS,
  checkForUpdates,
  installMacDmgUpdate,
  readInstalledBuildNumber,
  resolveManifestUrl,
} from './auto-update.js';
import { DISCARD_CHOICES, dialogCopyFor, discardButtons, discardChoiceFrom } from './dialog-copy.js';
import { allowedExternalUrl } from './external-url.js';
import { readFileBytes, readTextFile, writeFileAtomic, writeTextFile } from './files.js';
import { MAX_IPC_BYTES, requireIpcBytes, requireIpcText } from './ipc-limits.js';
import { installApplicationMenu } from './menu.js';
import { menuLocaleFromTag, type MenuLocale } from './menu-template.js';
import {
  boundsIntersectAnyDisplay,
  listRecentFiles,
  rememberRecentFile,
  rememberWindowBounds,
  storedWindowBounds,
} from './preferences.js';
import { clearRecovery, readRecovery, writeRecovery } from './recovery.js';
import { safeFetchText } from './safe-fetch.js';

/** Largest image file read through the insert-image dialog (25 MiB, matching model limit). */
const MAX_IMAGE_IPC_BYTES = 25 * 1024 * 1024;

const currentDirectory = path.dirname(fileURLToPath(import.meta.url));
const preloadPath = path.join(currentDirectory, '..', 'preload', 'preload.cjs');
const rendererEntry = path.join(currentDirectory, '..', 'renderer', 'index.html');
const developmentServerUrl = process.env.CELLFORGE_RENDERER_URL;
const smokeTest = process.argv.includes('--smoke-test');

/** Maximum length accepted for a document name coming over IPC. */
const MAX_DOCUMENT_NAME_LENGTH = 512;

/** Maximum length accepted for a suggested save file name. */
const MAX_SUGGESTED_NAME_LENGTH = 255;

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
    allowReadPath(filePath);
    return { command: 'check-open', path: filePath };
  }
  return process.argv.includes('--smoke-model') ? { command: 'check-model' } : undefined;
})();

/** Window background, painted before the first frame so no white flash appears. */
const WINDOW_BACKGROUND = '#f5f1ea';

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

/** Whether diagnostic smoke logging is active for this process. */
const smokeLogging = smokeLogPath !== undefined || smokeTest || smokeCheck !== undefined;

/**
 * Records a startup stage for the smoke test.
 *
 * Stays quiet in normal production launches so stdout is not spammed.
 *
 * @param message Stage description.
 */
function smokeLog(message: string): void {
  if (!smokeLogging) return;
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
let windowCreation: Promise<void> | undefined;
let documentState: DocumentState = { dirty: false };
let allowClose = false;
let quitRequested = false;
let rendererReady = false;
let pendingOpenPath: string | undefined;

/** Whether a smoke check has already been asked for. */
let smokeCheckRequested = false;
let smokeTestTimer: NodeJS.Timeout | undefined;

if (process.env.CELLFORGE_USER_DATA !== undefined) {
  app.setPath('userData', process.env.CELLFORGE_USER_DATA);
  app.setPath('sessionData', path.join(process.env.CELLFORGE_USER_DATA, 'session'));
}

/**
 * Sanitizes a renderer-supplied suggested file name for a save dialog.
 *
 * Strips directory segments and rejects control NULs or oversized strings so
 * `defaultPath` can never steer the native save dialog to an unexpected folder.
 *
 * @param raw Candidate suggested name.
 * @param fallback Safe default name when `raw` is invalid.
 * @returns A plain basename.
 */
function sanitizeSuggestedName(raw: unknown, fallback: string): string {
  if (typeof raw !== 'string') return fallback;
  const trimmed = raw.trim();
  if (trimmed === '' || trimmed.includes('\0') || trimmed.length > MAX_SUGGESTED_NAME_LENGTH) return fallback;
  const base = path.basename(trimmed.replace(/\\/g, '/'));
  if (base === '' || base === '.' || base === '..') return fallback;
  return base;
}

/**
 * Validates a document state payload reported by the renderer.
 *
 * Only paths already present on the allowlist are accepted so a compromised
 * renderer cannot spoof a represented file on macOS.
 *
 * @param raw Arbitrary IPC payload.
 * @returns Validated `DocumentState`, or `undefined` when malformed.
 */
function parseDocumentState(raw: unknown): DocumentState | undefined {
  if (typeof raw !== 'object' || raw === null) return undefined;
  const candidate = raw as Record<string, unknown>;
  if (typeof candidate.dirty !== 'boolean') return undefined;
  if (candidate.path !== undefined && typeof candidate.path !== 'string') return undefined;
  if (candidate.path === undefined) return { dirty: candidate.dirty };
  const allowed = isPathAllowed(candidate.path) ? normalizeAllowedPath(candidate.path) : undefined;
  return allowed === undefined ? { dirty: candidate.dirty } : { dirty: candidate.dirty, path: allowed };
}

/**
 * Applies the document state reported by the renderer to the window.
 *
 * @param state Path and modification flag of the document being edited.
 */
function applyDocumentState(state: DocumentState): void {
  documentState = state;
  if (mainWindow === undefined) return;
  const name = state.path === undefined ? dialogCopyFor(appLocale).untitled : path.basename(state.path);
  mainWindow.setTitle(`${state.dirty ? '• ' : ''}${name} — CellForge`);
  if (process.platform === 'darwin') {
    mainWindow.setDocumentEdited(state.dirty);
    if (state.path === undefined || !isPathAllowed(state.path)) mainWindow.setRepresentedFilename('');
    else mainWindow.setRepresentedFilename(state.path);
  }
}

/**
 * Sends a menu command to the renderer.
 *
 * @param message Command to deliver.
 */
function sendCommand(message: CommandMessage): void {
  mainWindow?.webContents.send(IPC.command, message);
}

/**
 * Locale the application's own chrome is rendered in.
 *
 * Read once after `app.whenReady()`, from the system: the menu and the native
 * dialogs are objects the system draws, and the locale they should follow is
 * the one the system states.
 */
let appLocale: MenuLocale = 'fr';

/**
 * Rebuilds the application menu so the recent-files list is current.
 *
 * A menu is a snapshot: entries added after `Menu.setApplicationMenu` never
 * appear, so the whole menu is reinstalled whenever the list changes.
 */
async function refreshMenu(): Promise<void> {
  const recent = await listRecentFiles();
  // Recent entries are paths this process already recorded; granting read-only
  // access lets `openPath` open them without authorizing blind overwrites.
  allowReadPaths(recent.map((file) => file.path));
  installApplicationMenu(sendCommand, recent, appLocale);
}

/**
 * Reads a workbook and remembers it in the recent-files list.
 *
 * Plain `.xlsx` workbooks receive read+write permission; macro-enabled
 * workbooks (`.xlsm`, `.xlsb`, `.xltm`, `.xlam`) and text files receive
 * read-only permission so `saveFile` can never overwrite them in place.
 *
 * @param filePath Path to read.
 * @returns The workbook bytes and identity.
 * @throws Error when the file cannot be read or exceeds {@link MAX_IPC_BYTES}.
 */
async function openWorkbook(filePath: string): Promise<OpenedFile> {
  const allowed = allowPath(filePath);
  if (allowed === undefined) throw new Error('Path rejected: expected an absolute filesystem path');
  const bytes = requireIpcBytes(await readFileBytes(allowed, MAX_IPC_BYTES));
  await rememberRecentFile(allowed);
  await refreshMenu();
  return { path: allowed, name: path.basename(allowed), bytes };
}

/**
 * Delivers any queued OS/CLI open request once the renderer has mounted.
 */
function flushPendingOpen(): void {
  if (!rendererReady || mainWindow === undefined || pendingOpenPath === undefined) return;
  const target = pendingOpenPath;
  pendingOpenPath = undefined;
  if (mainWindow.isMinimized()) mainWindow.restore();
  mainWindow.focus();
  mainWindow.webContents.send(IPC.openRequest, target);
}

/**
 * Asks the renderer to open a workbook the system handed to the application.
 *
 * Queues the path when the window is not created yet or React has not reported
 * its first document state, preventing the launch race where `IPC.openRequest`
 * would be dropped before the listener mounts.
 *
 * @param filePath Path to open.
 */
function requestOpen(filePath: string): void {
  const allowed = allowReadPath(filePath);
  if (allowed === undefined) return;
  if (!rendererReady || mainWindow === undefined) {
    pendingOpenPath = allowed;
    if (app.isReady() && mainWindow === undefined) void ensureWindow();
    return;
  }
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
    openWorkbook(requireReadablePath(filePath)),
  );

  ipcMain.handle(IPC.saveFile, async (_event, request: unknown): Promise<SaveFileResult> => {
    try {
      if (typeof request !== 'object' || request === null) {
        throw new Error('Payload rejected: expected a save request');
      }
      const candidate = request as Record<string, unknown>;
      const bytes = requireIpcBytes(candidate.bytes);
      let target: string;
      if (candidate.path === undefined) {
        if (mainWindow === undefined) {
          quitRequested = false;
          return { canceled: true };
        }
        const copy = dialogCopyFor(appLocale);
        const result = await dialog.showSaveDialog(mainWindow, {
          title: copy.saveWorkbookTitle,
          defaultPath: sanitizeSuggestedName(candidate.suggestedName, `${copy.untitled}.xlsx`),
          filters: [{ name: copy.saveWorkbookAsFilter, extensions: ['xlsx'] }],
        });
        if (result.canceled || result.filePath === undefined) {
          quitRequested = false;
          return { canceled: true };
        }
        const allowed = allowWritePath(result.filePath, 'workbook');
        if (allowed === undefined) {
          throw new Error('Path rejected: macro-enabled or text files cannot be overwritten as workbooks');
        }
        target = allowed;
      } else {
        target = requireWritablePath(candidate.path, 'workbook');
      }
      await writeFileAtomic(target, bytes);
      await rememberRecentFile(target);
      await refreshMenu();
      return { canceled: false, path: target };
    } catch (error) {
      quitRequested = false;
      throw error;
    }
  });

  ipcMain.handle(IPC.recentFiles, async () => {
    const recent = await listRecentFiles();
    allowReadPaths(recent.map((file) => file.path));
    return recent;
  });

  ipcMain.handle(IPC.autosave, async (_event, request: unknown): Promise<void> => {
    // A recovery copy is a safety net, not a requirement: a profile directory
    // that cannot be written must not interrupt the editing it protects.
    try {
      if (typeof request !== 'object' || request === null) {
        throw new Error('Payload rejected: expected an autosave request');
      }
      const candidate = request as Record<string, unknown>;
      const bytes = requireIpcBytes(candidate.bytes);
      if (
        typeof candidate.name !== 'string' ||
        candidate.name.trim() === '' ||
        candidate.name.length > MAX_DOCUMENT_NAME_LENGTH ||
        candidate.name.includes('\0')
      ) {
        throw new Error('Payload rejected: invalid document name');
      }
      const documentPath =
        candidate.documentPath === undefined ? undefined : requireReadablePath(candidate.documentPath);
      await writeRecovery(recoveryDirectory(), {
        name: candidate.name,
        bytes,
        ...(documentPath === undefined ? {} : { documentPath }),
      });
    } catch (error) {
      console.warn(`Autosave failed: ${error instanceof Error ? error.message : String(error)}`);
    }
  });

  ipcMain.handle(IPC.recoverDocument, async (): Promise<RecoveredDocument | null> => {
    const recovered = await readRecovery(recoveryDirectory(), MAX_IPC_BYTES);
    if (recovered === undefined) return null;
    const rawDocumentPath = recovered.entry.documentPath;
    let allowedDocumentPath: string | undefined;
    if (rawDocumentPath !== undefined) {
      if (/\.xlsx$/i.test(rawDocumentPath) && !isMacroWorkbookPath(rawDocumentPath)) {
        // Restore workbook write access so Cmd+S works after recovery even when
        // the file is no longer in the recent-files list.
        allowedDocumentPath = allowPath(rawDocumentPath);
      } else if (/\.(xlsm|xlsb|xltx|xltm|xlam)$/i.test(rawDocumentPath)) {
        allowedDocumentPath = allowReadPath(rawDocumentPath);
      }
    }
    smokeLog(`CELLFORGE_RECOVERY_FOUND: ${recovered.entry.name}`);
    return {
      name: recovered.entry.name,
      savedAt: recovered.entry.savedAt,
      bytes: recovered.bytes,
      ...(allowedDocumentPath === undefined ? {} : { documentPath: allowedDocumentPath }),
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
    // Read-only permission: an imported CSV must never become writable via `saveFile`.
    const allowed = allowReadPath(chosen);
    if (allowed === undefined) return null;
    const text = requireIpcText(await readTextFile(allowed, MAX_IPC_BYTES));
    return { path: allowed, name: path.basename(allowed), text };
  });

  ipcMain.handle(IPC.exportCsv, async (_event, request: unknown): Promise<SaveFileResult> => {
    if (typeof request !== 'object' || request === null) {
      throw new Error('Payload rejected: expected an export request');
    }
    const candidate = request as Record<string, unknown>;
    const text = requireIpcText(candidate.text);
    let target: string;
    if (candidate.path === undefined) {
      if (mainWindow === undefined) return { canceled: true };
      const copy = dialogCopyFor(appLocale);
      const result = await dialog.showSaveDialog(mainWindow, {
        title: copy.exportCsvTitle,
        defaultPath: sanitizeSuggestedName(candidate.suggestedName, `${copy.untitled}.csv`),
        filters: [{ name: copy.csvFilter, extensions: ['csv'] }],
      });
      if (result.canceled || result.filePath === undefined) return { canceled: true };
      const allowed = allowWritePath(result.filePath, 'csv');
      if (allowed === undefined) {
        throw new Error('Path rejected: workbook files cannot be overwritten by a CSV export');
      }
      target = allowed;
    } else {
      target = requireWritablePath(candidate.path, 'csv');
    }
    await writeTextFile(target, text);
    return { canceled: false, path: target };
  });

  ipcMain.handle(IPC.exportPdf, async (_event, request: unknown): Promise<SaveFileResult> => {
    if (typeof request !== 'object' || request === null) {
      throw new Error('Payload rejected: expected a PDF export request');
    }
    const candidate = request as Record<string, unknown>;
    const bytes = requireIpcBytes(candidate.bytes);
    let target: string;
    if (candidate.path === undefined) {
      if (mainWindow === undefined) return { canceled: true };
      const copy = dialogCopyFor(appLocale);
      const result = await dialog.showSaveDialog(mainWindow, {
        title: copy.exportPdfTitle,
        defaultPath: sanitizeSuggestedName(candidate.suggestedName, `${copy.untitled}.pdf`),
        filters: [{ name: copy.pdfFilter, extensions: ['pdf'] }],
      });
      if (result.canceled || result.filePath === undefined) return { canceled: true };
      const allowed = allowWritePath(result.filePath, 'pdf');
      if (allowed === undefined) {
        throw new Error('Path rejected: workbook or text files cannot be overwritten by a PDF export');
      }
      target = allowed;
    } else {
      target = requireWritablePath(candidate.path, 'pdf');
    }
    await writeFileAtomic(target, bytes);
    return { canceled: false, path: target };
  });

  ipcMain.handle(IPC.pickImage, async (): Promise<PickedImage | null> => {
    if (mainWindow === undefined) return null;
    const copy = dialogCopyFor(appLocale);
    const result = await dialog.showOpenDialog(mainWindow, {
      title: copy.pickImageTitle,
      properties: ['openFile'],
      filters: [
        { name: copy.imageFilesFilter, extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp'] },
        { name: copy.allFilesFilter, extensions: ['*'] },
      ],
    });
    const chosen = result.filePaths[0];
    if (result.canceled || chosen === undefined) return null;
    const allowed = allowReadPath(chosen);
    if (allowed === undefined) return null;
    const bytes = requireIpcBytes(await readFileBytes(allowed, MAX_IMAGE_IPC_BYTES));
    return { name: path.basename(allowed), bytes };
  });

  ipcMain.handle(IPC.pickDataFile, async (): Promise<ImportedText | null> => {
    if (mainWindow === undefined) return null;
    const copy = dialogCopyFor(appLocale);
    const result = await dialog.showOpenDialog(mainWindow, {
      title: copy.pickDataFileTitle,
      properties: ['openFile'],
      filters: [
        { name: copy.dataFilesFilter, extensions: ['csv', 'json', 'txt', 'tsv'] },
        { name: copy.allFilesFilter, extensions: ['*'] },
      ],
    });
    const chosen = result.filePaths[0];
    if (result.canceled || chosen === undefined) return null;
    const allowed = allowReadPath(chosen);
    if (allowed === undefined) return null;
    const text = requireIpcText(await readTextFile(allowed, MAX_IPC_BYTES));
    return { path: allowed, name: path.basename(allowed), text };
  });

  ipcMain.handle(IPC.readDataFile, async (_event, filePath: unknown): Promise<string> => {
    const allowed = requireReadablePath(filePath);
    return requireIpcText(await readTextFile(allowed, MAX_IPC_BYTES));
  });

  ipcMain.handle(IPC.pickWorkbookBytes, async (): Promise<OpenedFile | null> => {
    if (mainWindow === undefined) return null;
    const copy = dialogCopyFor(appLocale);
    const result = await dialog.showOpenDialog(mainWindow, {
      title: copy.pickSourceWorkbookTitle,
      properties: ['openFile'],
      filters: [
        { name: copy.workbookFilter, extensions: ['xlsx', 'xlsm'] },
        { name: copy.allFilesFilter, extensions: ['*'] },
      ],
    });
    const chosen = result.filePaths[0];
    if (result.canceled || chosen === undefined) return null;
    const allowed = allowReadPath(chosen);
    if (allowed === undefined) return null;
    const bytes = requireIpcBytes(await readFileBytes(allowed, MAX_IPC_BYTES));
    return { path: allowed, name: path.basename(allowed), bytes };
  });

  ipcMain.handle(IPC.fetchQueryUrl, async (_event, rawUrl: unknown): Promise<string> => {
    if (typeof rawUrl !== 'string') {
      throw new Error('Payload rejected: expected a URL string');
    }
    return safeFetchText(rawUrl);
  });

  ipcMain.handle(IPC.printPage, async (): Promise<void> => {
    if (mainWindow === undefined) return;
    await new Promise<void>((resolve) => {
      mainWindow!.webContents.print({ silent: false, printBackground: true }, () => resolve());
    });
  });

  ipcMain.handle(IPC.confirmDiscard, async (_event, rawName: unknown): Promise<DiscardChoice> => {
    if (mainWindow === undefined) return 'discard';
    const copy = dialogCopyFor(appLocale);
    const name =
      typeof rawName === 'string' && rawName.trim() !== ''
        ? rawName.replace(/\0/g, '').slice(0, MAX_DOCUMENT_NAME_LENGTH)
        : copy.untitled;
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
    const choice = discardChoiceFrom(result.response);
    if (choice === 'cancel') quitRequested = false;
    return choice;
  });

  ipcMain.on(IPC.setDocumentState, (event, rawState: unknown) => {
    // Only the window that owns the document may update it.
    if (mainWindow === undefined || event.sender !== mainWindow.webContents) return;
    const state = parseDocumentState(rawState);
    if (state === undefined) return;
    applyDocumentState(state);
    rendererReady = true;
    flushPendingOpen();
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

  ipcMain.on(IPC.closeWindow, (event) => {
    if (mainWindow === undefined || event.sender !== mainWindow.webContents) return;
    allowClose = true;
    const shouldQuit = quitRequested;
    quitRequested = false;
    if (shouldQuit) app.quit();
    else mainWindow.close();
  });

  ipcMain.handle(IPC.getUpdateStatus, () => updateStatus);

  ipcMain.handle(IPC.checkUpdates, async (_event, interactive?: unknown) =>
    runUpdateCheck(interactive === true),
  );

  ipcMain.handle(IPC.installUpdate, async () => {
    const win = mainWindow;
    if (win === undefined || win.isDestroyed()) return { ok: false, message: 'No active window.' };
    if (updateStatus.state !== 'available') {
      const refreshed = await runUpdateCheck(false);
      if (refreshed.state !== 'available') {
        return { ok: false, message: 'No update available.' };
      }
      return promptAndInstallUpdate(win, refreshed);
    }
    return promptAndInstallUpdate(win, updateStatus);
  });
}

let updateStatus: UpdateStatus = { state: 'idle', currentVersion: app.getVersion() };
let updateCheckInFlight: Promise<UpdateStatus> | null = null;

function broadcastUpdateStatus(next: UpdateStatus): void {
  updateStatus = next;
  if (mainWindow !== undefined && !mainWindow.isDestroyed()) {
    mainWindow.webContents.send(IPC.updateStatus, next);
  }
}

async function promptAndInstallUpdate(
  win: BrowserWindow,
  available: Extract<UpdateStatus, { state: 'available' }>,
): Promise<{ ok: boolean; message?: string }> {
  const copy = dialogCopyFor(appLocale);
  const buttons =
    process.platform === 'darwin'
      ? [copy.updateInstallAndRelaunch, copy.updateDownloadDmg, copy.updateLater]
      : [copy.updateDownloadDmg, copy.updateLater];
  const choice = await dialog.showMessageBox(win, {
    type: 'info',
    buttons,
    defaultId: 0,
    cancelId: buttons.length - 1,
    message: copy.updateAvailableMessage(available.latestVersion),
    detail: copy.updateAvailableDetail(available.currentVersion),
  });

  if (process.platform === 'darwin' && choice.response === 0) {
    if (available.url === undefined) {
      return { ok: false, message: 'Missing download URL in update manifest.' };
    }
    broadcastUpdateStatus({
      state: 'installing',
      currentVersion: available.currentVersion,
      latestVersion: available.latestVersion,
    });
    try {
      await installMacDmgUpdate({ url: available.url, sha256: available.sha256 });
      allowClose = true;
      app.quit();
      return { ok: true };
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      broadcastUpdateStatus(available);
      const fallback = await dialog.showMessageBox(win, {
        type: 'error',
        buttons: [copy.updateDownloadDmg, copy.close],
        defaultId: 0,
        cancelId: 1,
        message: copy.updateInstallFailedMessage,
        detail: message,
      });
      if (fallback.response === 0 && available.url !== undefined) {
        const safeUrl = allowedExternalUrl(available.url);
        if (safeUrl !== undefined) await shell.openExternal(safeUrl);
      }
      return { ok: false, message };
    }
  }

  const downloadIdx = process.platform === 'darwin' ? 1 : 0;
  if (choice.response === downloadIdx && available.url !== undefined) {
    const safeUrl = allowedExternalUrl(available.url);
    if (safeUrl !== undefined) await shell.openExternal(safeUrl);
    return { ok: true };
  }
  return { ok: false };
}

async function runUpdateCheck(interactive = false): Promise<UpdateStatus> {
  if (updateCheckInFlight !== null) return updateCheckInFlight;
  const currentVersion = app.getVersion();
  const currentBuild = readInstalledBuildNumber();
  const manifestUrl = resolveManifestUrl(app.getPath('userData'));
  broadcastUpdateStatus({ state: 'checking', currentVersion });

  updateCheckInFlight = (async () => {
    const result = await checkForUpdates({ currentVersion, currentBuild, manifestUrl });
    broadcastUpdateStatus(result);
    if (interactive && mainWindow !== undefined && !mainWindow.isDestroyed()) {
      const copy = dialogCopyFor(appLocale);
      if (result.state === 'available') {
        await promptAndInstallUpdate(mainWindow, result);
      } else if (result.state === 'up-to-date') {
        await dialog.showMessageBox(mainWindow, {
          type: 'info',
          buttons: ['OK'],
          message: copy.updateUpToDateMessage(currentVersion),
          detail: copy.updateUpToDateDetail,
        });
      } else if (result.state === 'failed') {
        await dialog.showMessageBox(mainWindow, {
          type: 'warning',
          buttons: ['OK'],
          message: copy.updateFailedMessage,
          detail: result.message,
        });
      }
    }
    return result;
  })();

  try {
    return await updateCheckInFlight;
  } finally {
    updateCheckInFlight = null;
  }
}

/**
 * Ensures a single application window exists without racing concurrent activations.
 */
function ensureWindow(): Promise<void> {
  if (mainWindow !== undefined) return Promise.resolve();
  if (windowCreation !== undefined) return windowCreation;
  windowCreation = createWindow().finally(() => {
    windowCreation = undefined;
  });
  return windowCreation;
}

/**
 * Creates the application window.
 */
async function createWindow(): Promise<void> {
  allowClose = false;
  quitRequested = false;
  documentState = { dirty: false };
  rendererReady = false;

  const bounds = await storedWindowBounds();
  const hasVisiblePosition =
    bounds !== undefined &&
    bounds.x !== undefined &&
    bounds.y !== undefined &&
    boundsIntersectAnyDisplay(
      bounds,
      screen.getAllDisplays().map((display) => display.workArea),
    );

  const window = new BrowserWindow({
    width: bounds?.width ?? 1280,
    height: bounds?.height ?? 820,
    ...(hasVisiblePosition ? { x: bounds.x, y: bounds.y } : {}),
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
    if (allowClose) return;
    // A window close event reached while `allowClose` is false did not come from
    // `before-quit`, so clear any stale quit flag before prompting.
    quitRequested = false;
    if (!documentState.dirty) return;
    event.preventDefault();
    sendCommand({ command: 'close-requested' });
  });

  window.on('closed', () => {
    mainWindow = undefined;
    allowClose = false;
    quitRequested = false;
    documentState = { dirty: false };
    rendererReady = false;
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

  // Forward renderer console lines only during smoke / diagnostic runs so
  // production launches do not spam stdout.
  if (smokeLogging) {
    window.webContents.on('console-message', (event) => {
      smokeLog(`CELLFORGE_SMOKE_STAGE: renderer console: ${event.message}`);
    });
  }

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
 * Returns the workbook path passed on a command line, if any.
 *
 * Ignores `argv[0]` (the executable path) and any option flags starting with `-`,
 * resolving relative paths against `workingDirectory` when supplied (e.g. by
 * `second-instance`).
 *
 * @param argv Command-line argument vector.
 * @param workingDirectory Optional working directory to resolve relative paths against.
 * @returns Absolute path, or `undefined` when no workbook argument is present.
 */
function pathFromArguments(argv: readonly string[], workingDirectory?: string): string | undefined {
  const candidate = argv
    .slice(1)
    .find((argument) => !argument.startsWith('-') && /\.(xlsx|xlsm)$/i.test(argument));
  if (candidate === undefined) return undefined;
  return workingDirectory === undefined ? path.resolve(candidate) : path.resolve(workingDirectory, candidate);
}

if (!app.requestSingleInstanceLock()) {
  smokeLog('CELLFORGE_SMOKE_STAGE: another instance already owns the application');
  app.quit();
} else {
  smokeLog('CELLFORGE_SMOKE_STAGE: single instance lock acquired');

  // macOS Finder double-clicks and dock drops arrive via `open-file`, which can
  // fire before `app.whenReady()`; register it up front and queue until mounted.
  app.on('open-file', (event, filePath) => {
    event.preventDefault();
    if (typeof filePath === 'string' && filePath.trim() !== '') {
      requestOpen(path.resolve(filePath));
    }
  });

  app.on('second-instance', (_event, argv, workingDirectory) => {
    const requested = pathFromArguments(argv, workingDirectory);
    if (requested === undefined) {
      if (mainWindow === undefined) {
        if (app.isReady()) void ensureWindow();
        return;
      }
      if (mainWindow.isMinimized()) mainWindow.restore();
      mainWindow.focus();
      return;
    }
    requestOpen(requested);
  });

  app.on('before-quit', (event) => {
    if (allowClose || mainWindow === undefined || !documentState.dirty) return;
    quitRequested = true;
    event.preventDefault();
    sendCommand({ command: 'close-requested' });
  });

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit();
  });

  app.on('activate', () => {
    if (mainWindow === undefined) void ensureWindow();
  });

  registerIpc();
  void start();
}

/**
 * Waits for the application to be ready, then installs the localized menu and
 * opens the window.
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
  await refreshMenu();

  const requested = pathFromArguments(process.argv);
  if (requested !== undefined) {
    const allowed = allowReadPath(requested);
    if (allowed !== undefined && pendingOpenPath === undefined) pendingOpenPath = allowed;
  }

  smokeLog('CELLFORGE_SMOKE_STAGE: creating the window');
  await ensureWindow();
  smokeLog('CELLFORGE_SMOKE_STAGE: window created');
  flushPendingOpen();

  const updaterDisabled =
    smokeTest ||
    smokeCheck !== undefined ||
    process.env.CELLFORGE_DISABLE_UPDATER === '1' ||
    process.env.NODE_ENV === 'test' ||
    process.argv.some((a) => a.startsWith('--remote-debugging-port'));
  if (!updaterDisabled) {
    const startupTimer = setTimeout(() => {
      void runUpdateCheck(false);
    }, 2_500);
    startupTimer.unref();
    const interval = setInterval(() => {
      void runUpdateCheck(false);
    }, CHECK_INTERVAL_MS);
    interval.unref();
  }
}
