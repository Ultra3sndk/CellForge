// @vitest-environment jsdom
/**
 * React DOM tests for {@link AppShell}: toolbar actions, formula bar,
 * search bar, notices, compatibility warnings, and status bar metrics.
 */

import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { useEffect } from 'react';
import { afterEach, describe, expect, it, vi } from 'vitest';

import type { CellForgeGridProps, GridHandle } from '../src/CellForgeGrid.js';
import type { FindOptions, FindPosition, FindResult } from '../src/search.js';

const mockHandleState = {
  activeCellText: '=SUM(A1:A2)',
  setActiveCellValue: vi.fn<(text: string) => void>(),
  insertChart: vi.fn<() => void>(),
  findNext: vi.fn<(query: string, options?: FindOptions, from?: FindPosition) => FindResult | undefined>(),
};

vi.mock('../src/CellForgeGrid.js', () => ({
  CellForgeGrid: (props: CellForgeGridProps) => {
    useEffect(() => {
      const handle: GridHandle = {
        loadWorkbook: vi.fn(),
        readWorkbook: vi.fn(() => undefined),
        markSaved: vi.fn(),
        setActiveCellValue: (text: string) => {
          mockHandleState.activeCellText = text;
          mockHandleState.setActiveCellValue(text);
        },
        getActiveCellText: () => mockHandleState.activeCellText,
        findNext: (query, options, from) => mockHandleState.findNext(query, options, from),
        replaceMatch: vi.fn(() => false),
        replaceAll: vi.fn(() => 0),
        goToCell: vi.fn(() => true),
        undo: vi.fn(),
        redo: vi.fn(),
        isDirty: () => false,
        insertChart: () => mockHandleState.insertChart(),
        getActiveSelectionA1: () => 'A1:B2',
      };
      props.onReady(handle);
    }, [props]);
    return (
      <div data-testid="mock-grid">
        <button
          type="button"
          data-testid="trigger-selection"
          onClick={() =>
            props.onSelectionChange({
              a1: 'A1:B2',
              count: 4,
              numericCount: 3,
              sum: 60,
              average: 20,
            })
          }
        >
          select
        </button>
      </div>
    );
  },
}));

import { AppShell } from '../src/AppShell.js';

afterEach(() => {
  cleanup();
  vi.clearAllMocks();
  mockHandleState.activeCellText = '=SUM(A1:A2)';
});

describe('AppShell DOM behavior', () => {
  it('wires toolbar buttons, notice dismiss, compatibility warnings, and status metrics', () => {
    const callbacks = {
      onGridReady: vi.fn(),
      onOpen: vi.fn(),
      onSave: vi.fn(),
      onSaveAs: vi.fn(),
      onNew: vi.fn(),
      onImportCsv: vi.fn(),
      onExportCsv: vi.fn(),
      onPageSetupPdf: vi.fn(),
      onDirtyChange: vi.fn(),
      onDismissNotice: vi.fn(),
    };

    render(
      <AppShell
        locale="fr"
        appVersion="0.1.0"
        documentName="Budget.xlsx"
        dirty={true}
        notice="Export reussi"
        warning={['Les macros VBA ne sont pas conservees.']}
        {...callbacks}
      />,
    );

    expect(screen.getByText('Budget.xlsx')).toBeTruthy();
    expect(screen.getByTitle('Modifications non enregistrées')).toBeTruthy();
    expect(screen.getByText('Export reussi')).toBeTruthy();
    expect(screen.getByText('Les macros VBA ne sont pas conservees.')).toBeTruthy();

    fireEvent.click(screen.getByText('Nouveau'));
    fireEvent.click(screen.getByText('Ouvrir'));
    fireEvent.click(screen.getByText('Enregistrer'));
    fireEvent.click(screen.getByText('Enregistrer sous'));
    fireEvent.click(screen.getByText('Importer un CSV'));
    fireEvent.click(screen.getByText('Exporter en CSV'));
    fireEvent.click(screen.getByText('PDF'));
    fireEvent.click(screen.getByText('Insérer un graphique'));
    fireEvent.click(screen.getByLabelText('Masquer'));

    expect(callbacks.onNew).toHaveBeenCalledTimes(1);
    expect(callbacks.onOpen).toHaveBeenCalledTimes(1);
    expect(callbacks.onSave).toHaveBeenCalledTimes(1);
    expect(callbacks.onSaveAs).toHaveBeenCalledTimes(1);
    expect(callbacks.onImportCsv).toHaveBeenCalledTimes(1);
    expect(callbacks.onExportCsv).toHaveBeenCalledTimes(1);
    expect(callbacks.onPageSetupPdf).toHaveBeenCalledTimes(1);
    expect(mockHandleState.insertChart).toHaveBeenCalledTimes(1);
    expect(callbacks.onDismissNotice).toHaveBeenCalledTimes(1);

    // Selection summary updates formula bar and status bar metrics.
    fireEvent.click(screen.getByTestId('trigger-selection'));
    expect(screen.getByText('A1:B2')).toBeTruthy();
    expect(screen.getByText('60')).toBeTruthy();
    expect(screen.getByText('20')).toBeTruthy();

    const formulaInput = screen.getByPlaceholderText('Saisissez une valeur ou une formule') as HTMLInputElement;
    expect(formulaInput.value).toBe('=SUM(A1:A2)');
    fireEvent.change(formulaInput, { target: { value: '42' } });
    fireEvent.keyDown(formulaInput, { key: 'Escape' });
    expect(formulaInput.value).toBe('=SUM(A1:A2)');

    fireEvent.change(formulaInput, { target: { value: '=A1*3' } });
    fireEvent.keyDown(formulaInput, { key: 'Enter' });
    expect(mockHandleState.setActiveCellValue).toHaveBeenCalledWith('=A1*3');
  });

  it('opens the search strip on findRequest, tracks matches, options, and closes on Escape', () => {
    mockHandleState.findNext
      .mockReturnValueOnce({
        match: { sheetId: 's1', sheetName: 'Feuille1', row: 1, col: 2, a1: 'C2', text: 'Cible' },
        index: 1,
        total: 2,
        wrapped: false,
      })
      .mockReturnValueOnce({
        match: { sheetId: 's1', sheetName: 'Feuille1', row: 0, col: 0, a1: 'A1', text: 'Cible' },
        index: 1,
        total: 1,
        wrapped: true,
      })
      .mockReturnValueOnce(undefined);

    const { rerender } = render(
      <AppShell
        locale="en"
        appVersion="0.1.0"
        documentName="Book.xlsx"
        dirty={false}
        findRequest={0}
        onGridReady={vi.fn()}
        onOpen={vi.fn()}
        onSave={vi.fn()}
        onSaveAs={vi.fn()}
        onNew={vi.fn()}
        onImportCsv={vi.fn()}
        onExportCsv={vi.fn()}
        onDirtyChange={vi.fn()}
      />,
    );

    expect(screen.queryByRole('search')).toBeNull();
    rerender(
      <AppShell
        locale="en"
        appVersion="0.1.0"
        documentName="Book.xlsx"
        dirty={false}
        findRequest={1}
        onGridReady={vi.fn()}
        onOpen={vi.fn()}
        onSave={vi.fn()}
        onSaveAs={vi.fn()}
        onNew={vi.fn()}
        onImportCsv={vi.fn()}
        onExportCsv={vi.fn()}
        onDirtyChange={vi.fn()}
      />,
    );

    const input = screen.getByRole('searchbox');
    fireEvent.change(input, { target: { value: 'Target' } });
    fireEvent.keyDown(input, { key: 'Enter' });
    expect(screen.getByRole('status').textContent).toContain('Feuille1!C2 (1/2)');

    fireEvent.click(screen.getByLabelText('Match case'));
    fireEvent.click(screen.getByLabelText('Entire cell'));
    fireEvent.click(screen.getByText('Next'));
    expect(mockHandleState.findNext).toHaveBeenLastCalledWith(
      'Target',
      { matchCase: true, entireCell: true },
      undefined,
    );
    expect(screen.getByRole('status').textContent).toContain('restarted from the top');

    fireEvent.click(screen.getByText('Next'));
    expect(screen.getByRole('status').textContent).toBe('No result');

    fireEvent.keyDown(input, { key: 'Escape' });
    expect(screen.queryByRole('search')).toBeNull();
  });

  it('opens the command palette and shortcuts modal via buttons and keyboard shortcuts', () => {
    const onRunSolver = vi.fn();
    render(
      <AppShell
        locale="fr"
        appVersion="0.1.0"
        documentName="Analyse.xlsx"
        dirty={false}
        extraCommands={[
          { id: 'solver', category: 'Analyse', label: 'Solveur d’optimisation', shortcut: '⌘⇧L', run: onRunSolver },
        ]}
        onGridReady={vi.fn()}
        onOpen={vi.fn()}
        onSave={vi.fn()}
        onSaveAs={vi.fn()}
        onNew={vi.fn()}
        onImportCsv={vi.fn()}
        onExportCsv={vi.fn()}
        onDirtyChange={vi.fn()}
      />,
    );

    // Open Command Palette via Cmd+Shift+P, filter, and run with Enter.
    fireEvent.keyDown(window, { key: 'p', metaKey: true, shiftKey: true });
    const paletteDialog = screen.getByRole('dialog', { name: 'Palette de commandes' });
    expect(paletteDialog).toBeTruthy();
    const filterInput = screen.getByRole('textbox', { name: 'Palette de commandes' });
    fireEvent.change(filterInput, { target: { value: 'solveur' } });
    fireEvent.keyDown(filterInput, { key: 'Enter' });
    expect(onRunSolver).toHaveBeenCalledTimes(1);
    expect(screen.queryByRole('dialog', { name: 'Palette de commandes' })).toBeNull();

    // Open Shortcuts guide via Cmd+/, verify content, and close with Escape.
    fireEvent.keyDown(window, { key: '/', metaKey: true });
    expect(screen.getByRole('dialog', { name: 'Raccourcis clavier — CellForge' })).toBeTruthy();
    fireEvent.keyDown(window, { key: 'Escape' });
    expect(screen.queryByRole('dialog', { name: 'Raccourcis clavier — CellForge' })).toBeNull();
  });
});
