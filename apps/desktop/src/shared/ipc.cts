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
  importCsv: 'cellforge:import-csv',
  exportCsv: 'cellforge:export-csv',
  exportPdf: 'cellforge:export-pdf',
  printPage: 'cellforge:print-page',
  pickImage: 'cellforge:pick-image',
  pickDataFile: 'cellforge:pick-data-file',
  readDataFile: 'cellforge:read-data-file',
  pickWorkbookBytes: 'cellforge:pick-workbook-bytes',
  fetchQueryUrl: 'cellforge:fetch-query-url',
  recentFiles: 'cellforge:recent-files',
  autosave: 'cellforge:autosave',
  recoverDocument: 'cellforge:recover-document',
  discardRecovery: 'cellforge:discard-recovery',
  confirmDiscard: 'cellforge:confirm-discard',
  closeWindow: 'cellforge:close-window',
  setDocumentState: 'cellforge:set-document-state',
  getUpdateStatus: 'cellforge:get-update-status',
  checkUpdates: 'cellforge:check-updates',
  installUpdate: 'cellforge:install-update',
  updateStatus: 'cellforge:update-status',
  command: 'cellforge:command',
  openRequest: 'cellforge:open-request',
} as const;

/** Status of the SwissNews-style remote update check. */
export type UpdateStatus =
  | { state: 'idle'; currentVersion: string }
  | { state: 'checking'; currentVersion: string }
  | { state: 'up-to-date'; currentVersion: string }
  | {
      state: 'available';
      currentVersion: string;
      latestVersion: string;
      build?: number;
      url?: string;
      sha256?: string;
    }
  | { state: 'installing'; currentVersion: string; latestVersion: string }
  | { state: 'failed'; currentVersion: string; message: string };

/** A workbook read from disk. */
export interface OpenedFile {
  path: string;
  /** Base name shown in the title bar and the recent-files list. */
  name: string;
  bytes: Uint8Array;
}

/** A picture read from disk for insertion onto a worksheet. */
export interface PickedImage {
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

/** A recovery copy the renderer asks the main process to keep. */
export interface AutosaveRequest {
  /** Path the document was last saved to, when it has one. */
  documentPath?: string;
  /** Base name shown to the user. */
  name: string;
  /** Content as it stands now. */
  bytes: Uint8Array;
}

/** A recovery copy a previous run left behind. */
export interface RecoveredDocument {
  name: string;
  documentPath?: string;
  /** When the copy was taken, ISO 8601. */
  savedAt: string;
  bytes: Uint8Array;
}

/** Commands the main process pushes to the user interface, mostly from menus. */
export type MenuCommand =
  | 'new'
  | 'open'
  | 'open-recent'
  | 'save'
  | 'save-as'
  | 'save-encrypted'
  | 'import-csv'
  | 'export-csv'
  | 'page-setup-pdf'
  | 'undo'
  | 'redo'
  | 'find'
  | 'replace'
  | 'paste-special'
  | 'insert-chart'
  | 'insert-sparkline'
  | 'insert-table'
  | 'insert-pivot'
  | 'insert-slicer'
  | 'pivot-panel'
  | 'insert-comment'
  | 'threaded-comments'
  | 'insert-drawing'
  | 'insert-hyperlink'
  | 'sort-filter'
  | 'conditional-format'
  | 'data-validation'
  | 'name-manager'
  | 'remove-duplicates'
  | 'text-to-columns'
  | 'manage-queries'
  | 'manage-external-links'
  | 'goal-seek'
  | 'solver'
  | 'flash-fill'
  | 'toggle-formulas'
  | 'formula-audit'
  | 'edit-rich-text'
  | 'automation-scripts'
  | 'protect-sheet'
  | 'freeze-panes'
  | 'freeze-top-row'
  | 'freeze-first-col'
  | 'unfreeze-panes'
  | 'command-palette'
  | 'shortcuts'
  | 'check-updates'
  | 'close-requested'
  /**
   * Exercises the whole file path — build a document, save it, read it back —
   * and reports what came back. Only the round-trip smoke test pushes it; it
   * does nothing a user can reach.
   */
  | 'check-roundtrip'
  /**
   * Modifies the document and writes a recovery copy of it, which is the first
   * half of the crash scenario the recovery smoke test plays out.
   */
  | 'check-autosave'
  /** Searches the loaded document and reports where the search landed. */
  | 'check-find'
  /** Puts a rich document through the grid and reports what came back. */
  | 'check-model'
  /**
   * Opens a file, mounts it in the grid, and reports what the grid gave back.
   *
   * The corpus harness measures the file layer on real workbooks and `check-model`
   * measures the grid on a document written for the occasion; this is the one
   * that measures the grid on the files a user actually has.
   */
  | 'check-open';

/** A command and the argument it carries, if any. */
export interface CommandMessage {
  command: MenuCommand;
  /** Path an `open-recent` command refers to. */
  path?: string;
  /**
   * Autosave interval the `check-autosave` command asks the interface to use.
   *
   * Twenty seconds is the right wait between copies for someone editing, and far
   * too long for a check that has to watch one happen.
   */
  intervalMs?: number;
}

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
  /** Writes a PDF document, asking for a path when none is given. */
  exportPdf(request: SaveFileRequest): Promise<SaveFileResult>;
  /** Opens the native OS print dialog for the current window. */
  printPage(): Promise<void>;
  /** Opens the system open dialog and reads an image file (PNG, JPEG, GIF, BMP). */
  pickImage(): Promise<PickedImage | null>;
  /** Opens the system open dialog and reads a CSV or JSON data file. */
  pickDataFile(): Promise<ImportedText | null>;
  /** Reads text from a previously authorized data file path (for query refresh). */
  readDataFile(path: string): Promise<string>;
  /** Opens the system open dialog and reads another workbook's bytes without replacing the current document. */
  pickWorkbookBytes(): Promise<OpenedFile | null>;
  /** Fetches UTF-8 text from a public http/https address via the SSRF-guarded main process. */
  fetchQueryUrl(url: string): Promise<string>;
  /** Lists recently opened workbooks that still exist. */
  recentFiles(): Promise<RecentFile[]>;
  /**
   * Keeps a recovery copy of the document being edited.
   *
   * The renderer owns the model, so it is the only side that can produce the
   * bytes; the main process is the only side that can write them. A failure to
   * keep a copy must never interrupt editing.
   */
  autosave(request: AutosaveRequest): Promise<void>;
  /** Reads the recovery copy a previous run left behind, when there is one. */
  recoverDocument(): Promise<RecoveredDocument | null>;
  /** Forgets the recovery copy, once the document is saved or discarded. */
  discardRecovery(): Promise<void>;
  /** Asks the user what to do about unsaved changes. */
  confirmDiscard(name: string): Promise<DiscardChoice>;
  /** Reports the current document so the window title and macOS proxy stay accurate. */
  setDocumentState(state: DocumentState): void;
  /** Closes the window after the renderer has handled a close request. */
  closeWindow(): void;
  /** Returns the current update status held by the main process. */
  getUpdateStatus(): Promise<UpdateStatus>;
  /** Checks the remote update manifest on demand. */
  checkUpdates(interactive?: boolean): Promise<UpdateStatus>;
  /** Prompts and installs an available update (1-click on macOS). */
  installUpdate(): Promise<{ ok: boolean; message?: string }>;
  /** Subscribes to update status changes pushed by the main process. */
  onUpdateStatus(listener: (status: UpdateStatus) => void): () => void;
  /** Subscribes to menu commands; returns an unsubscribe function. */
  onCommand(listener: (message: CommandMessage) => void): () => void;
  /**
   * Subscribes to files the system asks the app to open, from a double-clicked
   * `.xlsx` or a second launch with a path argument.
   */
  onOpenRequested(listener: (path: string) => void): () => void;
}
