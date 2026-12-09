// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import {
  createEmptyWorkbook,
  setCellValue,
  setFormula,
  type WorkbookModel,
} from '@cellforge/model';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { AuditLayer } from '../src/AuditLayer.js';
import { SolverDialog } from '../src/AnalysisDialogs.js';
import { copyFor } from '../src/i18n.js';
import { FormulaAuditDialog, RichTextDialog, ScriptsDialog } from '../src/Palier3Dialogs.js';

afterEach(() => {
  cleanup();
});

describe('Palier 3 DOM overlays and dialogs', () => {
  const copy = copyFor('en');

  it('renders AuditLayer precedent/dependent SVG arrows and Show-Formulas badges', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Audit' });
    const sheet = wb.sheets[0]!;
    sheet.showFormulas = true;
    setCellValue(sheet, 'A1', 10);
    setFormula(sheet, 'B1', 'A1*2');

    const { container } = render(
      <AuditLayer
        sheet={sheet}
        arrows={[
          { sheetName: 'Audit', fromRow: 0, fromCol: 0, toRow: 0, toCol: 1, kind: 'precedent' },
          { sheetName: 'Audit', fromRow: 0, fromCol: 1, toRow: 1, toCol: 1, kind: 'dependent' },
        ]}
      />,
    );

    expect(screen.getByText('=A1*2')).toBeTruthy();
    expect(container.querySelectorAll('svg line')).toHaveLength(2);
  });

  it('renders FormulaAuditDialog steps, precedents, dependents, and triggers trace callbacks', () => {
    const onTracePrecedents = vi.fn();
    const onTraceDependents = vi.fn();
    const onClearArrows = vi.fn();
    const onToggleShowFormulas = vi.fn();
    const onJumpToCell = vi.fn();

    render(
      <FormulaAuditDialog
        copy={copy}
        showFormulas={false}
        audit={{
          sheet: 'Audit',
          cell: 'C1',
          formula: 'A1+B1',
          precedents: [{ sheet: 'Audit', rangeA1: 'A1', label: 'A1', fromRow: 0, fromCol: 0, toRow: 0, toCol: 0 }],
          dependents: [{ sheet: 'Audit', rangeA1: 'D1', label: 'D1', fromRow: 0, fromCol: 3, toRow: 0, toCol: 3 }],
          steps: [
            { expression: 'A1', result: '10' },
            { expression: '(A1 + B1)', result: '30' },
          ],
          finalResult: '30',
        }}
        onClose={vi.fn()}
        onTracePrecedents={onTracePrecedents}
        onTraceDependents={onTraceDependents}
        onClearArrows={onClearArrows}
        onToggleShowFormulas={onToggleShowFormulas}
        onJumpToCell={onJumpToCell}
      />,
    );

    expect(screen.getByText('=A1+B1')).toBeTruthy();
    expect(screen.getAllByText('30').length).toBeGreaterThanOrEqual(2);
    fireEvent.click(screen.getByText(`${copy.auditTracePrecedents} (1)`));
    expect(onTracePrecedents).toHaveBeenCalledTimes(1);
    fireEvent.click(screen.getByText(`${copy.auditTraceDependents} (1)`));
    expect(onTraceDependents).toHaveBeenCalledTimes(1);
    fireEvent.click(screen.getByText(copy.auditClearArrows));
    expect(onClearArrows).toHaveBeenCalledTimes(1);
    fireEvent.click(screen.getByRole('button', { name: 'A1' }));
    expect(onJumpToCell).toHaveBeenCalledWith('Audit', 'A1');
  });

  it('edits and commits multi-run cell rich text in RichTextDialog', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Notes' });
    setCellValue(wb.sheets[0]!, 'A1', 'Hello');
    let committed: WorkbookModel | undefined;

    render(
      <RichTextDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        cellKey="A1"
        onClose={vi.fn()}
        onCommit={(next) => {
          committed = next;
        }}
      />,
    );

    fireEvent.click(screen.getByText(`+ ${copy.richTextAddSegment}`));
    const secondInput = screen.getByLabelText(`${copy.richTextSegmentText} 2`);
    fireEvent.change(secondInput, { target: { value: ' World' } });
    fireEvent.click(screen.getByText(copy.chartApply));

    expect(committed?.sheets[0]!.cells.get('A1')?.v).toBe('Hello World');
    expect(committed?.sheets[0]!.cells.get('A1')?.richText).toHaveLength(1);
  });

  it('saves and runs automation scripts in ScriptsDialog and supports Solver save/load', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Auto' });
    const onCommit = vi.fn();
    const onRunScript = vi.fn().mockReturnValue({
      ok: true,
      workbook: wb,
      logs: ['Done!'],
      ops: 3,
      durationMs: 2,
    });

    render(
      <ScriptsDialog
        copy={copy}
        workbook={wb}
        onClose={vi.fn()}
        onCommit={onCommit}
        onRunScript={onRunScript}
      />,
    );

    fireEvent.click(screen.getByText(copy.scriptRun));
    expect(onRunScript).toHaveBeenCalledTimes(1);
    expect(screen.getByText('Done!')).toBeTruthy();
    cleanup();

    const onSaveModel = vi.fn();
    const onLoadModel = vi.fn().mockReturnValue({
      objective: 'C5',
      goal: 'min' as const,
      variables: ['A1:A3'],
      constraints: [],
      nonNegative: true,
      method: 'simplex' as const,
    });

    render(
      <SolverDialog
        copy={copy}
        initialObjectiveCell="B1"
        onClose={vi.fn()}
        onRun={vi.fn()}
        onSaveModel={onSaveModel}
        onLoadModel={onLoadModel}
      />,
    );

    fireEvent.click(screen.getByText(copy.solverLoadModel));
    expect(onLoadModel).toHaveBeenCalledTimes(1);
    fireEvent.click(screen.getByText(copy.solverSaveModel));
    expect(onSaveModel).toHaveBeenCalledWith(
      expect.objectContaining({ objective: 'C5', goal: 'min', method: 'simplex' }),
    );
  });
});
