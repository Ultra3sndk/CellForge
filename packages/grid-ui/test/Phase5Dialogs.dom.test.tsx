// @vitest-environment jsdom
/**
 * React DOM tests covering every Phase 5 dialog component in both French and English.
 */

import {
  addExternalLink,
  createEmptyWorkbook,
  createExternalLink,
  setCellValue,
  setFormula,
  type WorkbookModel,
} from '@cellforge/model';
import { cleanup, fireEvent, render, screen, waitFor } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';

import {
  GoalSeekDialog,
  SolverDialog,
  type GoalSeekDialogDraft,
  type GoalSeekDialogOutcome,
  type SolverDialogDraft,
  type SolverDialogOutcome,
} from '../src/AnalysisDialogs.js';
import { ExternalLinksDialog, QueriesDialog } from '../src/DataDialogs.js';
import { copyFor } from '../src/i18n.js';
import { PageSetupPdfDialog } from '../src/PageSetupPdfDialog.js';
import { CommentDialog, DrawingDialog, PivotDialog, TableDialog } from '../src/SheetObjectsDialogs.js';

/** Minimal valid 1x1 PNG image bytes. */
const PNG_1X1 = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
  0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90, 0x77, 0x53,
  0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41, 0x54, 0x08, 0xd7, 0x63, 0xf8, 0xff, 0xff, 0x3f,
  0x00, 0x05, 0xfe, 0x02, 0xfe, 0xdc, 0xcc, 0x59, 0xe7, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e,
  0x44, 0xae, 0x42, 0x60, 0x82,
]);

function sampleWorkbook(): WorkbookModel {
  const wb = createEmptyWorkbook({ firstSheetName: 'Ventes' });
  const sheet = wb.sheets[0]!;
  setCellValue(sheet, 'A1', 'Region');
  setCellValue(sheet, 'B1', 'Produit');
  setCellValue(sheet, 'C1', 'Montant');
  setCellValue(sheet, 'A2', 'Nord');
  setCellValue(sheet, 'B2', 'Alpha');
  setCellValue(sheet, 'C2', 120);
  setCellValue(sheet, 'A3', 'Sud');
  setCellValue(sheet, 'B3', 'Beta');
  setCellValue(sheet, 'C3', 280);
  setFormula(sheet, 'C4', 'SUM(C2:C3)');
  return wb;
}

afterEach(() => {
  cleanup();
});

describe('PageSetupPdfDialog', () => {
  it('computes live page count and submits setup for save and PDF export', async () => {
    const wb = sampleWorkbook();
    const copy = copyFor('fr');
    const onSavePageSetup = vi.fn();
    const onExportPdf = vi.fn(async () => undefined);
    const onClose = vi.fn();

    render(
      <PageSetupPdfDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        onClose={onClose}
        onSavePageSetup={onSavePageSetup}
        onExportPdf={onExportPdf}
      />,
    );

    expect(screen.getByText('1')).toBeTruthy();
    fireEvent.change(screen.getByLabelText(copy.pageOrientation), { target: { value: 'landscape' } });
    fireEvent.click(screen.getByLabelText(copy.pagePrintGridlines));
    fireEvent.click(screen.getByText(copy.pageSaveSetup));

    expect(onSavePageSetup).toHaveBeenCalledTimes(1);
    expect(onSavePageSetup.mock.calls[0]?.[0]).toMatchObject({
      orientation: 'landscape',
      printGridlines: true,
    });

    fireEvent.click(screen.getByText(copy.pageExportPdf));
    await waitFor(() => expect(onExportPdf).toHaveBeenCalledTimes(1));
  });
});

describe('GoalSeekDialog and SolverDialog', () => {
  it('runs Goal Seek preview then applies when converged', async () => {
    const copy = copyFor('en');
    const onRun = vi.fn<(draft: GoalSeekDialogDraft, apply: boolean) => Promise<GoalSeekDialogOutcome>>(
      async () => ({
        converged: true,
        x: 25,
        value: 100,
        error: 0,
        evaluations: 4,
        method: 'newton',
        target: 'Ventes!B2',
        changing: 'Ventes!A2',
      }),
    );
    const onClose = vi.fn();

    render(
      <GoalSeekDialog copy={copy} initialTargetCell="B2" onClose={onClose} onRun={onRun} />,
    );

    fireEvent.change(screen.getByLabelText(copy.goalSeekTargetValue), { target: { value: '100' } });
    fireEvent.click(screen.getByText(copy.dialogRun));

    await waitFor(() => expect(screen.getByText(copy.goalSeekConverged)).toBeTruthy());
    fireEvent.click(screen.getByText(copy.chartApply));
    await waitFor(() => expect(onRun).toHaveBeenCalledTimes(2));
    expect(onRun.mock.calls[1]?.[1]).toBe(true);
    expect(onClose).toHaveBeenCalledTimes(1);
  });

  it('edits dynamic constraints and runs Solver', async () => {
    const copy = copyFor('fr');
    const onRun = vi.fn<(draft: SolverDialogDraft, apply: boolean) => Promise<SolverDialogOutcome>>(
      async () => ({
        status: 'optimal',
        method: 'simplex',
        message: 'Optimal solution found',
        objective: 420,
        variables: [{ cell: 'A1', value: 10 }],
        calculations: 6,
      }),
    );
    const onClose = vi.fn();

    render(
      <SolverDialog copy={copy} initialObjectiveCell="C1" onClose={onClose} onRun={onRun} />,
    );

    fireEvent.click(screen.getByText(`+ ${copy.solverAddConstraint}`));
    fireEvent.change(screen.getByLabelText(copy.solverConstraintCell), { target: { value: 'A1' } });
    fireEvent.change(screen.getByLabelText(copy.solverConstraintRhs), { target: { value: '10' } });
    fireEvent.click(screen.getByText(copy.dialogRun));

    await waitFor(() => expect(screen.getByText('optimal')).toBeTruthy());
    expect(onRun.mock.calls[0]?.[0].constraints).toEqual([{ cell: 'A1', op: '<=', rhs: 10 }]);
  });
});

describe('SheetObjectsDialogs', () => {
  it('creates a structured table and commits it to the workbook', () => {
    const wb = sampleWorkbook();
    const copy = copyFor('fr');
    const onCommit = vi.fn<(next: WorkbookModel) => void>();

    render(
      <TableDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="A1:C3"
        onClose={vi.fn()}
        onCommit={onCommit}
      />,
    );

    fireEvent.click(screen.getByText(copy.tableCreate));
    expect(onCommit).toHaveBeenCalledTimes(1);
    const updated = onCommit.mock.calls[0]![0];
    expect(updated.sheets[0]!.tables).toHaveLength(1);
    expect(updated.sheets[0]!.tables![0]!.ref).toBe('A1:C3');
  });

  it('creates and lists a cell note', () => {
    const wb = sampleWorkbook();
    const copy = copyFor('en');
    const onCommit = vi.fn<(next: WorkbookModel) => void>();

    render(
      <CommentDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialCell="B2"
        onClose={vi.fn()}
        onCommit={onCommit}
      />,
    );

    fireEvent.change(screen.getByLabelText(copy.commentAuthor), { target: { value: 'Alice' } });
    fireEvent.change(screen.getByLabelText(copy.commentText), { target: { value: 'Check Q1' } });
    fireEvent.click(screen.getByText(copy.commentSave));

    expect(onCommit).toHaveBeenCalledTimes(1);
    expect(onCommit.mock.calls[0]![0].sheets[0]!.comments?.[0]).toMatchObject({
      ref: 'B2',
      author: 'Alice',
      text: 'Check Q1',
    });
  });

  it('inserts both a vector shape and a local PNG image', async () => {
    const wb = sampleWorkbook();
    const copy = copyFor('fr');
    const onCommit = vi.fn<(next: WorkbookModel) => void>();

    render(
      <DrawingDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialCell="D2"
        onClose={vi.fn()}
        onPickImage={async () => ({ name: 'logo.png', bytes: PNG_1X1 })}
        onCommit={onCommit}
      />,
    );

    fireEvent.change(screen.getByLabelText(copy.drawingText), { target: { value: 'KPI' } });
    fireEvent.click(screen.getByText(copy.drawingInsert));
    expect(onCommit).toHaveBeenCalledTimes(1);
    expect(onCommit.mock.calls[0]![0].sheets[0]!.drawings?.[0]?.kind).toBe('shape');

    // Switch to Image tab and insert PNG.
    fireEvent.click(screen.getByText(copy.drawingTabImage));
    fireEvent.click(screen.getByText(copy.drawingChooseImage));
    await waitFor(() => expect(screen.getByDisplayValue('logo.png')).toBeTruthy());
    fireEvent.click(screen.getByText(copy.drawingInsert));
    expect(onCommit).toHaveBeenCalledTimes(2);
    expect(onCommit.mock.calls[1]![0].sheets[0]!.drawings?.[0]?.kind).toBe('image');
  });

  it('creates and refreshes a pivot table from detected headers', () => {
    const wb = sampleWorkbook();
    const copy = copyFor('en');
    const onCommit = vi.fn<(next: WorkbookModel) => void>();

    render(
      <PivotDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="A1:C3"
        onClose={vi.fn()}
        onCommit={onCommit}
      />,
    );

    fireEvent.change(screen.getByLabelText(copy.pivotValueField), { target: { value: 'Montant' } });
    fireEvent.click(screen.getByText(copy.pivotCreate));

    expect(onCommit).toHaveBeenCalledTimes(1);
    const next = onCommit.mock.calls[0]![0];
    expect(next.sheets[0]!.pivots).toHaveLength(1);
    expect(next.sheets[0]!.cells.get('E1')?.v).toBe('Region');
  });
});

describe('DataDialogs', () => {
  it('creates a file query with filter and row-limit steps and runs it', async () => {
    const wb = sampleWorkbook();
    const copy = copyFor('fr');
    const onCreateAndRun = vi.fn<(workbookWithQuery: WorkbookModel, queryName: string) => Promise<void>>(
      async () => undefined,
    );

    render(
      <QueriesDialog
        copy={copy}
        workbook={wb}
        onClose={vi.fn()}
        onPickDataFile={async () => ({ path: '/tmp/sales.csv', name: 'sales.csv', text: 'a,b\n1,2' })}
        onCreateAndRun={onCreateAndRun}
        onRefreshQuery={vi.fn(async () => undefined)}
        onRefreshAll={vi.fn(async () => undefined)}
        onCommit={vi.fn()}
      />,
    );

    fireEvent.click(screen.getByText(copy.queryChooseFile));
    await waitFor(() => expect(screen.getByDisplayValue('/tmp/sales.csv')).toBeTruthy());
    fireEvent.change(screen.getByLabelText(copy.queryFilterColumn), { target: { value: 'Region' } });
    fireEvent.change(screen.getByLabelText(copy.queryFilterValue), { target: { value: 'Nord' } });
    fireEvent.change(screen.getByLabelText(copy.queryRowLimit), { target: { value: '50' } });
    fireEvent.click(screen.getByText(copy.queryCreate));

    await waitFor(() => expect(onCreateAndRun).toHaveBeenCalledTimes(1));
    const createdModel = onCreateAndRun.mock.calls[0]![0];
    expect(createdModel.queries?.[0]?.steps).toEqual([
      { kind: 'filterRows', column: 'Region', op: 'contains', value: 'Nord' },
      { kind: 'keepRows', count: 50 },
    ]);
  });

  it('lists cached external links and triggers refresh and removal', async () => {
    const wb = sampleWorkbook();
    const link = createExternalLink({
      target: 'budget-2026.xlsx',
      sheetNames: ['Feuil1'],
    });
    link.cache.push({ sheet: 'Feuil1', cells: [{ ref: 'A1', t: 'n', v: 99 }] });
    addExternalLink(wb, link);

    const copy = copyFor('en');
    const onRefreshLinkFromFile = vi.fn(async () => undefined);
    const onCommit = vi.fn<(next: WorkbookModel) => void>();

    render(
      <ExternalLinksDialog
        copy={copy}
        workbook={wb}
        onClose={vi.fn()}
        onRefreshLinkFromFile={onRefreshLinkFromFile}
        onCommit={onCommit}
      />,
    );

    expect(screen.getByText('[1] budget-2026.xlsx')).toBeTruthy();
    fireEvent.click(screen.getByText(copy.externalLinkPickSource));
    await waitFor(() => expect(onRefreshLinkFromFile).toHaveBeenCalledWith(link.id));

    fireEvent.click(screen.getByText(copy.dialogRemove));
    expect(onCommit).toHaveBeenCalledTimes(1);
    expect(onCommit.mock.calls[0]![0].externalLinks).toBeUndefined();
  });
});
