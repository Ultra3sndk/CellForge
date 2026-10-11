/**
 * The interface between the sandboxed renderer and the main process.
 *
 * The renderer has no Node access: every file operation goes through these
 * channels, whose names and payloads are declared once here and shared by the
 * main process, the preload bridge, and the user interface.
 *
 * The file extension is `.cts` on purpose. A sandboxed preload must be CommonJS,
 * and a CommonJS module cannot load an ES module, so the one module both sides
 * need at run time has to be CommonJS as well. The main process, which is an ES
 * module, imports it without difficulty.
 */

/** Channel names. Kept in one object so a typo cannot silently create a dead channel. */
export const IPC = {
  openFile: 'cellforge:open-file',
  openPath: 'cellforge:open-path',
  saveFile: 'cellforge:save-file',
  saveFileAs: 'cellforge:save-file-as',
  importCsv: 'cellforge:import-csv',
  exportCsv: 'cellforge:export-csv',
  recentFiles: 'cellforge:recent-files',
  confirmDiscard: 'cellforge:confirm-discard',
  closeWindow: 'cellforge:close-window',
  setDocumentState: 'cellforge:set-document-state',
  command: 'cellforge:command',
  openRequest: 'cellforge:open-request',
} as const;

/** A workbook read from disk. */
export interface OpenedFile {
  path: string;
  /** Base name shown in the title bar and the recent-files list. */
  name: string;
  bytes: Uint8Array;
}

/** A text file read from disk, decoded by the main process. */
export interface ImportedText {
  path: string;
  /** Base name, used to name the worksheet the content lands in. */
  name: string;
  text: string;
}

/** A request to persist text, such as a CSV export. */
export interface SaveTextRequest {
  /** Target path; omitted to open the system save dialog. */
  path?: string;
  /** File name proposed in the save dialog. */
  suggestedName: string;
  text: string;
}

/** A request to persist workbook bytes. */
export interface SaveFileRequest {
  /** Target path; omitted to open the system save dialog. */
  path?: string;
  /** File name proposed in the save dialog. */
  suggestedName: string;
  bytes: Uint8Array;
}

/** Outcome of a save. */
export interface SaveFileResult {
  canceled: boolean;
  path?: string;
}

/** An entry of the recent-files list. */
export interface RecentFile {
  path: string;
  name: string;
  openedAt: string;
}

/** Commands the main process pushes to the user interface, mostly from menus. */
export type MenuCommand =
  | 'new'
  | 'open'
  | 'save'
  | 'save-as'
  | 'import-csv'
  | 'export-csv'
  | 'undo'
  | 'redo'
  | 'find'
  | 'close-requested';

/** Answer to "this document has unsaved changes". */
export type DiscardChoice = 'save' | 'discard' | 'cancel';

/** Document state the renderer reports so the window can present it correctly. */
export interface DocumentState {
  path?: string;
  dirty: boolean;
}

/** The API the preload bridge exposes as `window.cellforge`. */
export interface CellForgeBridge {
  /** Opens the system open dialog and reads the chosen workbook. */
  openFile(): Promise<OpenedFile | null>;
  /** Reads a workbook by path, for the recent-files list and window drops. */
  openPath(path: string): Promise<OpenedFile>;
  /** Writes workbook bytes, asking for a path when none is given. */
  saveFile(request: SaveFileRequest): Promise<SaveFileResult>;
  /** Opens the system open dialog and reads the chosen text file. */
  importCsv(): Promise<ImportedText | null>;
  /** Writes text, asking for a path when none is given. */
  exportCsv(request: SaveTextRequest): Promise<SaveFileResult>;
  /** Lists recently opened workbooks that still exist. */
  recentFiles(): Promise<RecentFile[]>;
  /** Asks the user what to do about unsaved changes. */
  confirmDiscard(name: string): Promise<DiscardChoice>;
  /** Reports the current document so the window title and macOS proxy stay accurate. */
  setDocumentState(state: DocumentState): void;
  /** Closes the window after the renderer has handled a close request. */
  closeWindow(): void;
  /** Subscribes to menu commands; returns an unsubscribe function. */
  onCommand(listener: (command: MenuCommand) => void): () => void;
  /**
   * Subscribes to files the system asks the app to open, from a double-clicked
   * `.xlsx` or a second launch with a path argument.
   */
  onOpenRequested(listener: (path: string) => void): () => void;
}
