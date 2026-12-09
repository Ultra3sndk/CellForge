// @vitest-environment jsdom
/**
 * React DOM integration tests for {@link App}:
 * - unsaved-changes confirmation (`cancel` vs `discard` vs `save`),
 * - `.xlsm` macro-preservation save flow (never overwrites in place),
 * - crash recovery restoration on startup,
 * - Phase 5 menu command dispatch and real vector PDF export over IPC.
 */

import { createEmptyWorkbook, setCellValue, type WorkbookModel } from '@cellforge/model';
import { writeWorkbook } from '@cellforge/xlsx-io';
import { act, cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { useEffect } from 'react';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import type { CellForgeGridProps, GridHandle } from '@cellforge/grid-ui';
import type {
  CellForgeBridge,
  CommandMessage,
  DiscardChoice,
  RecoveredDocument,
  SaveFileRequest,
  SaveFileResult,
} from '../src/shared/ipc.cjs';

function installBridge(bridge: CellForgeBridge): void {
  Object.defineProperty(window, 'cellforge', {
    value: bridge,
    configurable: true,
    writable: true,
  });
}

let currentModel: WorkbookModel = createEmptyWorkbook({ firstSheetName: 'Feuille1' });
let currentDirty = false;
let lastDirtyChange: ((dirty: boolean) => void) | undefined;

vi.mock('../../../packages/grid-ui/src/CellForgeGrid.js', () => ({
  CellForgeGrid: (props: CellForgeGridProps) => {
    lastDirtyChange = props.onDirtyChange;
    useEffect(() => {
      const handle: GridHandle = {
        loadWorkbook: (next, options) => {
          currentModel = next;
          currentDirty = options?.dirty === true;
        },
        readWorkbook: () => currentModel,
        markSaved: () => {
          currentDirty = false;
        },
        setActiveCellValue: (text) => {
          setCellValue(currentModel.sheets[0]!, 'A1', text);
          currentDirty = true;
          props.onDirtyChange(true);
        },
        getActiveCellText: () => String(currentModel.sheets[0]?.cells.get('A1')?.v ?? ''),
        findNext: () => undefined,
        replaceMatch: () => false,
        replaceAll: () => 0,
        goToCell: () => true,
        undo: vi.fn(),
        redo: vi.fn(),
        isDirty: () => currentDirty,
        insertChart: vi.fn(),
        getActiveSelectionA1: () => 'A1:B2',
      };
      props.onReady(handle);
    }, [props]);
    return <div data-testid="mock-cellforge-grid" />;
  },
}));

import { App } from '../src/renderer/App.js';

function createMockBridge(overrides: Partial<CellForgeBridge> = {}): {
  bridge: CellForgeBridge;
  emitCommand: (message: CommandMessage) => void;
} {
  let commandListener: ((message: CommandMessage) => void) | undefined;
  const bridge: CellForgeBridge = {
    openFile: vi.fn(async () => null),
    openPath: vi.fn(async (filePath: string) => {
      throw new Error(`Unexpected openPath(${filePath})`);
    }),
    saveFile: vi.fn(async () => ({ canceled: false, path: '/tmp/saved.xlsx' })),
    importCsv: vi.fn(async () => null),
    exportCsv: vi.fn(async () => ({ canceled: true })),
    exportPdf: vi.fn(async () => ({ canceled: false, path: '/tmp/report.pdf' })),
    printPage: vi.fn(async () => undefined),
    pickImage: vi.fn(async () => null),
    pickDataFile: vi.fn(async () => null),
    readDataFile: vi.fn(async () => ''),
    pickWorkbookBytes: vi.fn(async () => null),
    fetchQueryUrl: vi.fn(async () => ''),
    recentFiles: vi.fn(async () => []),
    autosave: vi.fn(async () => undefined),
    recoverDocument: vi.fn(async () => null),
    discardRecovery: vi.fn(async () => undefined),
    confirmDiscard: vi.fn(async (): Promise<DiscardChoice> => 'cancel'),
    setDocumentState: vi.fn(),
    closeWindow: vi.fn(),
    getUpdateStatus: vi.fn(async () => ({ state: 'idle' as const, currentVersion: '1.0.0' })),
    checkUpdates: vi.fn(async () => ({ state: 'up-to-date' as const, currentVersion: '1.0.0' })),
    installUpdate: vi.fn(async () => ({ ok: false })),
    onUpdateStatus: vi.fn(() => () => undefined),
    onCommand: vi.fn((listener: (message: CommandMessage) => void) => {
      commandListener = listener;
      return () => {
        commandListener = undefined;
      };
    }),
    onOpenRequested: vi.fn(() => () => undefined),
    ...overrides,
  };
  return {
    bridge,
    emitCommand: (message) => {
      commandListener?.(message);
    },
  };
}

beforeEach(() => {
  currentModel = createEmptyWorkbook({ firstSheetName: 'Feuille1' });
  setCellValue(currentModel.sheets[0]!, 'A1', 'Initial');
  currentDirty = false;
  Object.defineProperty(navigator, 'languages', { value: ['fr-FR'], configurable: true });
});

afterEach(() => {
  cleanup();
  vi.clearAllMocks();
  delete (window as { cellforge?: CellForgeBridge }).cellforge;
});

describe('App renderer integration', () => {
  it('respects confirmDiscard cancel vs discard before replacing a dirty document', async () => {
    const confirmDiscard = vi.fn<() => Promise<DiscardChoice>>()
      .mockResolvedValueOnce('cancel')
      .mockResolvedValueOnce('discard');
    const { bridge } = createMockBridge({ confirmDiscard });
    installBridge(bridge);

    render(<App />);
    act(() => {
      lastDirtyChange?.(true);
    });

    // Cancel keeps the existing document.
    fireEvent.click(screen.getByText('Nouveau'));
    await waitFor(() => expect(confirmDiscard).toHaveBeenCalledTimes(1));
    expect(currentModel.sheets[0]?.cells.get('A1')?.v).toBe('Initial');

    // Discard replaces it with a fresh empty workbook.
    fireEvent.click(screen.getByText('Nouveau'));
    await waitFor(() => expect(confirmDiscard).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(currentModel.sheets[0]?.cells.get('A1')).toBeUndefined());
  });

  it('never overwrites an opened .xlsm file in place and announces macro preservation', async () => {
    const source = createEmptyWorkbook({ firstSheetName: 'Macros' });
    setCellValue(source.sheets[0]!, 'A1', 'Budget');
    const bytes = await writeWorkbook(source);

    const saveFile = vi.fn<(request: SaveFileRequest) => Promise<SaveFileResult>>(async () => ({
      canceled: false,
      path: '/tmp/budget.xlsx',
    }));
    const { bridge } = createMockBridge({
      openFile: vi.fn(async () => ({ path: '/tmp/budget.xlsm', name: 'budget.xlsm', bytes })),
      saveFile,
    });
    installBridge(bridge);

    render(<App />);
    fireEvent.click(screen.getByText('Ouvrir'));
    await waitFor(() => expect(screen.getByText('budget.xlsm')).toBeTruthy());

    fireEvent.click(screen.getByText('Enregistrer'));
    await waitFor(() => expect(saveFile).toHaveBeenCalledTimes(1));

    // Must NOT pass `path: '/tmp/budget.xlsm'` — Save As copy with `.xlsx` suggestion!
    const request = saveFile.mock.calls[0]![0];
    expect(request.path).toBeUndefined();
    expect(request.suggestedName).toBe('budget.xlsx');
    await waitFor(() => expect(screen.getByText(/laisse le fichier d’origine intact/)).toBeTruthy());
  });

  it('restores a crash recovery document as dirty on startup', async () => {
    const crashed = createEmptyWorkbook({ firstSheetName: 'Secours' });
    setCellValue(crashed.sheets[0]!, 'A1', 'Donnees sauvees');
    const bytes = await writeWorkbook(crashed);
    const recovered: RecoveredDocument = {
      name: 'projet.xlsx',
      documentPath: '/tmp/projet.xlsx',
      savedAt: '2026-12-03T07:00:00.000Z',
      bytes,
    };

    const { bridge } = createMockBridge({
      recoverDocument: vi.fn(async () => recovered),
    });
    installBridge(bridge);

    render(<App />);
    await waitFor(() => expect(screen.getByText(/Copie de secours restaurée/)).toBeTruthy());
    expect(currentModel.sheets[0]?.cells.get('A1')?.v).toBe('Donnees sauvees');
    expect(currentDirty).toBe(true);
  });

  it('opens Phase 5 dialogs from menu commands and exports a valid vector PDF', async () => {
    const exportPdf = vi.fn<(request: SaveFileRequest) => Promise<SaveFileResult>>(async () => ({
      canceled: false,
      path: '/tmp/rapport.pdf',
    }));
    const { bridge, emitCommand } = createMockBridge({ exportPdf });
    installBridge(bridge);

    render(<App />);

    act(() => {
      emitCommand({ command: 'page-setup-pdf' });
    });
    await waitFor(() => expect(screen.getByRole('dialog', { name: 'Mise en page et export PDF' })).toBeTruthy());

    fireEvent.click(screen.getByText('Exporter en PDF'));
    await waitFor(() => expect(exportPdf).toHaveBeenCalledTimes(1));
    const pdfRequest = exportPdf.mock.calls[0]![0];
    expect(pdfRequest.suggestedName).toBe('Sans titre.pdf');
    expect(new TextDecoder().decode(pdfRequest.bytes.slice(0, 8))).toBe('%PDF-1.4');

    // Verify other Phase 5 menu commands open their respective dialogs.
    const menuDialogs: [CommandMessage['command'], string][] = [
      ['goal-seek', 'Valeur cible'],
      ['solver', 'Solveur d’optimisation'],
      ['insert-table', 'Tableaux structurés'],
      ['insert-comment', 'Notes de cellule'],
      ['insert-drawing', 'Formes et images'],
      ['insert-pivot', 'Tableaux croisés dynamiques'],
      ['manage-queries', 'Requêtes d’import (CSV / JSON / Web)'],
      ['manage-external-links', 'Liaisons vers d’autres classeurs'],
    ];

    for (const [command, dialogTitle] of menuDialogs) {
      act(() => {
        emitCommand({ command });
      });
      await waitFor(() => expect(screen.getByRole('dialog', { name: dialogTitle })).toBeTruthy());
      fireEvent.keyDown(window, { key: 'Escape' });
      await waitFor(() => expect(screen.queryByRole('dialog', { name: dialogTitle })).toBeNull());
    }
  });
});
