// @vitest-environment jsdom
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import {
  addDrawing,
  addPivot,
  addSparkline,
  createChart,
  createEmptyWorkbook,
  createPivotTable,
  createShape,
  createSparkline,
  setCellValue,
  setComment,
  type WorkbookModel,
} from '@cellforge/model';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { ChartSvg } from '../src/chart-svg.js';
import { resolveChartData } from '../src/chart-data.js';
import { CommentsSparklinesLayer } from '../src/CommentsSparklinesLayer.js';
import { DrawingLayer } from '../src/DrawingLayer.js';
import { copyFor } from '../src/i18n.js';
import { PageSetupPdfDialog } from '../src/PageSetupPdfDialog.js';
import { PivotSidePanel } from '../src/PivotSidePanel.js';
import { SparklineDialog } from '../src/SparklineDialog.js';

afterEach(() => {
  cleanup();
});

describe('Palier 2 visual overlays, side panel, and dialogs', () => {
  const copy = copyFor('en');

  it('renders interactive drawings, comments, sparklines, and combo chart SVG', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Visual' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'C1', 'Rate');
    setCellValue(sheet, 'A2', 'Jan');
    setCellValue(sheet, 'B2', 100);
    setCellValue(sheet, 'C2', 15);
    setCellValue(sheet, 'A3', 'Feb');
    setCellValue(sheet, 'B3', 140);
    setCellValue(sheet, 'C3', 22);

    setComment(sheet, 'B2', 'Check Q1 target', { author: 'Alice', visible: true });
    addSparkline(sheet, createSparkline({ cell: 'D2', dataRange: 'B2:C2', type: 'line', showMarkers: true }));
    addDrawing(sheet, createShape(sheet, { preset: 'star5', at: 'E2', fill: '0B6E4F', text: 'KPI' }));

    const onEditComment = vi.fn();
    render(
      <CommentsSparklinesLayer
        copy={copy}
        workbook={wb}
        sheet={sheet}
        onEditComment={onEditComment}
      />,
    );
    expect(screen.getByText('Check Q1 target')).toBeTruthy();
    fireEvent.click(screen.getByLabelText(`${copy.commentEditHint} (B2)`));
    expect(onEditComment).toHaveBeenCalledWith('B2');
    cleanup();

    const onEditDrawing = vi.fn();
    render(
      <DrawingLayer
        copy={copy}
        sheet={sheet}
        onChange={vi.fn()}
        onEdit={onEditDrawing}
      />,
    );
    fireEvent.doubleClick(screen.getByText('KPI'));
    expect(onEditDrawing).toHaveBeenCalledTimes(1);
    cleanup();

    const combo = createChart(sheet, { type: 'col', title: 'Combo', dataRange: 'A1:C3' });
    combo.comboSecondaryType = 'line';
    combo.xAxisTitle = 'Month';
    combo.yAxisTitle = 'Amount';
    const { container } = render(
      <ChartSvg chart={combo} series={resolveChartData(wb, sheet, combo)} width={360} height={220} />,
    );
    expect(container.querySelector('polyline')).not.toBeNull();
    expect(screen.getByText('Month')).toBeTruthy();
    expect(screen.getByText('Amount')).toBeTruthy();
  });

  it('configures and refreshes a pivot table via PivotSidePanel and inserts sparklines via SparklineDialog', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Region');
    setCellValue(sheet, 'B1', 'Sales');
    setCellValue(sheet, 'A2', 'Nord');
    setCellValue(sheet, 'B2', 10);
    setCellValue(sheet, 'A3', 'Sud');
    setCellValue(sheet, 'B3', 25);

    const pivot = createPivotTable(wb, sheet, {
      sourceRange: 'A1:B3',
      rowFields: ['Region'],
      dataFields: [{ name: 'Sales', aggregation: 'sum' }],
      location: 'D1',
    });
    addPivot(sheet, pivot);

    let committed: WorkbookModel | undefined;
    render(
      <PivotSidePanel
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        onClose={vi.fn()}
        onCommit={(next) => {
          committed = next;
        }}
      />,
    );
    fireEvent.click(screen.getByText(copy.pivotPanelApplyRefresh));
    expect(committed?.sheets[0]?.cells.get('D2')?.v).toBe('Nord');
    expect(committed?.sheets[0]?.cells.get('E2')?.v).toBe(10);
    cleanup();

    let spkCommitted: WorkbookModel | undefined;
    render(
      <SparklineDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        initialCell="C2"
        initialRange="B2:B3"
        onClose={vi.fn()}
        onCommit={(next) => {
          spkCommitted = next;
        }}
      />,
    );
    fireEvent.click(screen.getByText(copy.sparklineAdd));
    expect(spkCommitted?.sheets[0]?.sparklines).toHaveLength(1);
    cleanup();

    const onPrint = vi.fn(async () => undefined);
    render(
      <PageSetupPdfDialog
        copy={copy}
        workbook={wb}
        sheetIndex={0}
        onClose={vi.fn()}
        onSavePageSetup={vi.fn()}
        onExportPdf={vi.fn(async () => undefined)}
        onPrint={onPrint}
      />,
    );
    expect(screen.getByText(copy.pagePreviewTitle)).toBeTruthy();
    fireEvent.click(screen.getByText(copy.pagePrintNow));
    expect(onPrint).toHaveBeenCalledTimes(1);
  });
});
