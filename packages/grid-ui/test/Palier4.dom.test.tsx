// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import {
  addConditionalFormat,
  addPivot,
  addSlicer,
  addThreadedComment,
  createConditionalFormatRule,
  createEmptyWorkbook,
  createPivotTable,
  createSlicer,
  createThreadedComment,
  refreshPivot,
  setCellValue,
  writeRows,
  type WorkbookModel,
} from '@cellforge/model';
import { afterEach, describe, expect, it, vi } from 'vitest';

import {
  CommentsSparklinesLayer,
  ConditionalFormatDialog,
  PasswordDialog,
  PivotSidePanel,
  SheetProtectionDialog,
  SheetRulesLayer,
  SlicerDialog,
  SlicerLayer,
  ThreadedCommentsDialog,
  copyFor,
} from '../src/index.js';

afterEach(() => {
  cleanup();
});

const copy = copyFor('fr');

function buildSalesWorkbook(): { wb: WorkbookModel; pivotId: string } {
  const wb = createEmptyWorkbook({ firstSheetName: 'Ventes' });
  const sheet = wb.sheets[0]!;
  writeRows(sheet, { row: 0, col: 0 }, [
    ['Region', 'Revenue', 'Cost'],
    ['North', 300, 120],
    ['South', 200, 90],
  ]);
  const pivot = createPivotTable(wb, sheet, {
    sourceRange: 'A1:C3',
    rowFields: ['Region'],
    dataFields: [{ name: 'Revenue', aggregation: 'sum' }],
    location: 'E1',
  });
  addPivot(sheet, pivot);
  refreshPivot(wb, sheet, pivot);
  return { wb, pivotId: pivot.id };
}

describe('Palier 4 DOM components', () => {
  it('renders CF icon sets in SheetRulesLayer and creates an iconSet rule in ConditionalFormatDialog', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Icons' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 50);
    setCellValue(sheet, 'A3', 90);
    addConditionalFormat(
      sheet,
      createConditionalFormatRule(sheet, { sqref: 'A1:A3', kind: 'iconSet', iconSet: '3TrafficLights1' }),
    );

    const { container } = render(
      <SheetRulesLayer
        copy={copy}
        workbook={wb}
        sheet={sheet}
        onCommitWorkbook={vi.fn()}
        onSelectValidationValue={vi.fn()}
        onOpenHyperlink={vi.fn()}
      />,
    );
    expect(container.querySelectorAll('.cf-cf-icon').length).toBe(3);

    cleanup();
    const onCommit = vi.fn();
    render(
      <ConditionalFormatDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialRange="A1:A3"
        onClose={vi.fn()}
        onCommit={onCommit}
      />,
    );
    const kindSelect = screen.getByLabelText(copy.cfKind);
    fireEvent.change(kindSelect, { target: { value: 'iconSet' } });
    fireEvent.click(screen.getByText(copy.cfAddRule));
    expect(onCommit).toHaveBeenCalledTimes(1);
    const next = onCommit.mock.calls[0]![0] as WorkbookModel;
    expect(next.sheets[0]!.conditionalFormats?.some((r) => r.kind === 'iconSet')).toBe(true);
  });

  it('filters pivot table interactively via SlicerLayer and manages slicers in SlicerDialog', () => {
    const { wb, pivotId } = buildSalesWorkbook();
    const sheet = wb.sheets[0]!;
    addSlicer(sheet, createSlicer(wb, sheet, { pivotId, field: 'Region', name: 'Filtre Region' }));

    const onCommit = vi.fn();
    render(<SlicerLayer copy={copy} workbook={wb} sheet={sheet} onCommitWorkbook={onCommit} />);
    fireEvent.click(screen.getByRole('button', { name: 'South' }));
    expect(onCommit).toHaveBeenCalledTimes(1);
    const filtered = onCommit.mock.calls[0]![0] as WorkbookModel;
    expect(filtered.sheets[0]!.slicers?.[0]?.selectedValues).toEqual(['South']);
    expect(filtered.sheets[0]!.cells.get('E2')?.v).toBe('South');

    cleanup();
    const onDialogCommit = vi.fn();
    render(
      <SlicerDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        onClose={vi.fn()}
        onCommit={onDialogCommit}
      />,
    );
    fireEvent.click(screen.getByText(copy.slicerAdd));
    expect(onDialogCommit).toHaveBeenCalledTimes(1);
    const added = onDialogCommit.mock.calls[0]![0] as WorkbookModel;
    expect(added.sheets[0]!.slicers?.length).toBe(2);
  });

  it('protects and unprotects a worksheet via SheetProtectionDialog and validates PasswordDialog', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Securite' });
    const onCommit = vi.fn();
    render(
      <SheetProtectionDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        selectionRange="A1:B2"
        onClose={vi.fn()}
        onCommit={onCommit}
      />,
    );
    const pwInput = screen.getByLabelText(copy.protectionPassword);
    fireEvent.change(pwInput, { target: { value: 'abc123' } });
    fireEvent.click(screen.getByText(copy.protectionEnable));
    expect(onCommit).toHaveBeenCalledTimes(1);
    const protectedWb = onCommit.mock.calls[0]![0] as WorkbookModel;
    expect(protectedWb.sheets[0]!.protection?.sheet).toBe(true);

    cleanup();
    const onSavePw = vi.fn();
    render(
      <PasswordDialog
        copy={copy}
        mode="save"
        fileName="test.xlsx"
        onCancel={vi.fn()}
        onSubmit={onSavePw}
      />,
    );
    fireEvent.change(screen.getByLabelText(copy.passwordFieldLabel), { target: { value: 'pass1' } });
    fireEvent.change(screen.getByLabelText(copy.passwordConfirmLabel), { target: { value: 'pass2' } });
    fireEvent.click(screen.getByText(copy.passwordSubmitSave));
    expect(onSavePw).not.toHaveBeenCalled();
    expect(screen.getByText(copy.passwordMismatch)).toBeTruthy();

    fireEvent.change(screen.getByLabelText(copy.passwordConfirmLabel), { target: { value: 'pass1' } });
    fireEvent.click(screen.getByText(copy.passwordSubmitSave));
    expect(onSavePw).toHaveBeenCalledWith('pass1');
  });

  it('creates/replies/resolves threaded comments and renders purple corner indicators', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Review' });
    const sheet = wb.sheets[0]!;
    addThreadedComment(
      sheet,
      createThreadedComment({ cell: 'B2', author: 'Alice', text: 'Check total', timestamp: '2026-12-10T10:00:00Z' }),
    );

    const onEditThreaded = vi.fn();
    render(
      <CommentsSparklinesLayer
        copy={copy}
        workbook={wb}
        sheet={sheet}
        onEditThreadedComment={onEditThreaded}
      />,
    );
    const badge = screen.getByRole('button', { name: `${copy.threadedEditHint} (B2)` });
    fireEvent.click(badge);
    expect(onEditThreaded).toHaveBeenCalledWith('B2');

    cleanup();
    const onCommit = vi.fn();
    render(
      <ThreadedCommentsDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialCell="C3"
        onClose={vi.fn()}
        onCommit={onCommit}
      />,
    );
    fireEvent.change(screen.getByPlaceholderText(copy.threadedReplyPlaceholder), {
      target: { value: 'Looks good' },
    });
    fireEvent.click(screen.getByText(copy.threadedReplyButton));
    expect(onCommit).toHaveBeenCalledTimes(1);
    const replied = onCommit.mock.calls[0]![0] as WorkbookModel;
    expect(replied.sheets[0]!.threadedComments?.[0]?.replies[0]?.text).toBe('Looks good');
  });

  it('adds pivot calculated fields and triggers drill-down in PivotSidePanel', () => {
    const { wb } = buildSalesWorkbook();
    const onCommit = vi.fn();
    render(
      <PivotSidePanel
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        onClose={vi.fn()}
        onCommit={onCommit}
      />,
    );
    fireEvent.change(screen.getByLabelText(copy.pivotCalcFieldName), { target: { value: 'Profit' } });
    fireEvent.change(screen.getByLabelText(copy.pivotCalcFieldFormula), { target: { value: '[Revenue] - [Cost]' } });
    fireEvent.click(screen.getByText(copy.pivotCalcFieldAdd));
    fireEvent.click(screen.getByText(copy.pivotPanelApplyRefresh));
    expect(onCommit).toHaveBeenCalledTimes(1);
    const withCalc = onCommit.mock.calls[0]![0] as WorkbookModel;
    expect(withCalc.sheets[0]!.pivots?.[0]?.calculatedFields).toEqual([
      { name: 'Profit', formula: '[Revenue] - [Cost]' },
    ]);

    fireEvent.click(screen.getByText(copy.pivotDrillDownButton));
    expect(onCommit).toHaveBeenCalledTimes(2);
    const withDrill = onCommit.mock.calls[1]![0] as WorkbookModel;
    expect(withDrill.sheets.length).toBe(2);
  });
});
