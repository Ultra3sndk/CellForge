/**
 * Preload bridge.
 *
 * Runs sandboxed, with Node disabled, in the renderer's own context isolation
 * boundary. It exposes exactly the operations declared in `CellForgeBridge` and
 * nothing else, so the user interface can never reach the file system directly.
 *
 * The file extension is `.cts` on purpose: a sandboxed preload must be
 * CommonJS, and TypeScript emits `.cjs` for `.cts` sources.
 */

import { contextBridge, ipcRenderer } from 'electron';

import {
  IPC,
  type AutosaveRequest,
  type CellForgeBridge,
  type CommandMessage,
  type DiscardChoice,
  type DocumentState,
  type ImportedText,
  type OpenedFile,
  type PickedImage,
  type RecentFile,
  type RecoveredDocument,
  type SaveFileRequest,
  type SaveFileResult,
  type SaveTextRequest,
  type UpdateStatus,
} from '../shared/ipc.cjs';

/**
 * Subscribes to a main-process event and returns the matching unsubscribe.
 *
 * @param channel Channel to listen on.
 * @param listener Callback receiving the event payload.
 * @returns A function removing the listener.
 */
function subscribe<T>(channel: string, listener: (payload: T) => void): () => void {
  const handler = (_event: unknown, payload: T): void => listener(payload);
  ipcRenderer.on(channel, handler);
  return () => {
    ipcRenderer.off(channel, handler);
  };
}

const bridge: CellForgeBridge = {
  openFile: () => ipcRenderer.invoke(IPC.openFile) as Promise<OpenedFile | null>,
  openPath: (filePath) => ipcRenderer.invoke(IPC.openPath, filePath) as Promise<OpenedFile>,
  saveFile: (request: SaveFileRequest) => ipcRenderer.invoke(IPC.saveFile, request) as Promise<SaveFileResult>,
  importCsv: () => ipcRenderer.invoke(IPC.importCsv) as Promise<ImportedText | null>,
  exportCsv: (request: SaveTextRequest) => ipcRenderer.invoke(IPC.exportCsv, request) as Promise<SaveFileResult>,
  exportPdf: (request: SaveFileRequest) => ipcRenderer.invoke(IPC.exportPdf, request) as Promise<SaveFileResult>,
  printPage: () => ipcRenderer.invoke(IPC.printPage) as Promise<void>,
  pickImage: () => ipcRenderer.invoke(IPC.pickImage) as Promise<PickedImage | null>,
  pickDataFile: () => ipcRenderer.invoke(IPC.pickDataFile) as Promise<ImportedText | null>,
  readDataFile: (filePath: string) => ipcRenderer.invoke(IPC.readDataFile, filePath) as Promise<string>,
  pickWorkbookBytes: () => ipcRenderer.invoke(IPC.pickWorkbookBytes) as Promise<OpenedFile | null>,
  fetchQueryUrl: (url: string) => ipcRenderer.invoke(IPC.fetchQueryUrl, url) as Promise<string>,
  recentFiles: () => ipcRenderer.invoke(IPC.recentFiles) as Promise<RecentFile[]>,
  autosave: (request: AutosaveRequest) => ipcRenderer.invoke(IPC.autosave, request) as Promise<void>,
  recoverDocument: () => ipcRenderer.invoke(IPC.recoverDocument) as Promise<RecoveredDocument | null>,
  discardRecovery: () => ipcRenderer.invoke(IPC.discardRecovery) as Promise<void>,
  confirmDiscard: (name) => ipcRenderer.invoke(IPC.confirmDiscard, name) as Promise<DiscardChoice>,
  setDocumentState: (state: DocumentState) => ipcRenderer.send(IPC.setDocumentState, state),
  closeWindow: () => ipcRenderer.send(IPC.closeWindow),
  getUpdateStatus: () => ipcRenderer.invoke(IPC.getUpdateStatus) as Promise<UpdateStatus>,
  checkUpdates: (interactive?: boolean) =>
    ipcRenderer.invoke(IPC.checkUpdates, interactive === true) as Promise<UpdateStatus>,
  installUpdate: () =>
    ipcRenderer.invoke(IPC.installUpdate) as Promise<{ ok: boolean; message?: string }>,
  onUpdateStatus: (listener) => subscribe<UpdateStatus>(IPC.updateStatus, listener),
  onCommand: (listener) => subscribe<CommandMessage>(IPC.command, listener),
  onOpenRequested: (listener) => subscribe<string>(IPC.openRequest, listener),
};

contextBridge.exposeInMainWorld('cellforge', bridge);
