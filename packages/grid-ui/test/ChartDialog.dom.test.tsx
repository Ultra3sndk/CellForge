// @vitest-environment jsdom
/**
 * React DOM tests for {@link ChartDialog} (including grouping, data labels,
 * trendline, 3D, delete, Escape) and {@link ChartLayer} (selection vs edit).
 */

import { createChart, createEmptyWorkbook, setCellValue } from '@cellforge/model';
import { cleanup, fireEvent, render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { ChartDialog, type ChartDialogDraft } from '../src/ChartDialog.js';
import { ChartLayer } from '../src/ChartLayer.js';
import { copyFor } from '../src/i18n.js';

afterEach(() => {
  cleanup();
});

describe('ChartDialog DOM behavior', () => {
  it('submits grouping, data labels, trendline, and legend options', () => {
    const onSubmit = vi.fn<(draft: ChartDialogDraft) => void>();
    const onCancel = vi.fn();
    const copy = copyFor('fr');

    render(
      <ChartDialog
        copy={copy}
        initialRange="A1:C4"
        onCancel={onCancel}
        onSubmit={onSubmit}
      />,
    );

    fireEvent.change(screen.getByLabelText(copy.chartTitle), { target: { value: 'Ventes Q1' } });
    fireEvent.change(screen.getByLabelText(copy.chartGrouping), { target: { value: 'stacked' } });
    fireEvent.click(screen.getByLabelText(copy.chartShowDataLabels));
    fireEvent.click(screen.getByLabelText(copy.chartTrendline));
    fireEvent.click(screen.getByLabelText(copy.chart3D));
    fireEvent.submit(screen.getByRole('dialog'));

    expect(onSubmit).toHaveBeenCalledTimes(1);
    expect(onSubmit).toHaveBeenCalledWith({
      type: 'col',
      title: 'Ventes Q1',
      showLegend: true,
      legendPosition: 'r',
      dataRange: 'A1:C4',
      view3D: true,
      radarFilled: false,
      grouping: 'stacked',
      showDataLabels: true,
      trendline: true,
    });
  });

  it('supports editing, deleting, and closing via Escape', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Mois');
    setCellValue(sheet, 'B1', 'CA');
    setCellValue(sheet, 'A2', 'Jan');
    setCellValue(sheet, 'B2', 100);
    const chart = createChart(sheet, {
      type: 'line',
      title: 'Tendance',
      dataRange: 'A1:B2',
      grouping: 'percentStacked',
      showDataLabels: true,
      trendline: true,
    });

    const onDelete = vi.fn();
    const onCancel = vi.fn();
    const copy = copyFor('en');

    render(
      <ChartDialog
        copy={copy}
        chart={chart}
        initialRange="A1:B2"
        onCancel={onCancel}
        onSubmit={vi.fn()}
        onDelete={onDelete}
      />,
    );

    expect((screen.getByLabelText(copy.chartGrouping) as HTMLSelectElement).value).toBe('percentStacked');
    expect((screen.getByLabelText(copy.chartShowDataLabels) as HTMLInputElement).checked).toBe(true);
    expect((screen.getByLabelText(copy.chartTrendline) as HTMLInputElement).checked).toBe(true);

    fireEvent.click(screen.getByText(copy.chartDelete));
    expect(onDelete).toHaveBeenCalledTimes(1);

    fireEvent.keyDown(window, { key: 'Escape' });
    expect(onCancel).toHaveBeenCalledTimes(1);
  });
});

describe('ChartLayer DOM behavior', () => {
  it('renders chart SVG, selects on click, and opens editor only on double click', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 'Cat');
    setCellValue(sheet, 'B1', 'Val');
    setCellValue(sheet, 'A2', 'X');
    setCellValue(sheet, 'B2', 42);
    setCellValue(sheet, 'A3', 'Y');
    setCellValue(sheet, 'B3', 84);
    const chart = createChart(sheet, {
      type: 'col',
      title: 'Demo',
      dataRange: 'A1:B3',
      showDataLabels: true,
      trendline: true,
    });
    sheet.charts = [chart];

    const onChange = vi.fn();
    const onEdit = vi.fn();
    const copy = copyFor('fr');

    const { container } = render(
      <ChartLayer copy={copy} workbook={wb} sheet={sheet} onChange={onChange} onEdit={onEdit} />,
    );

    const svg = container.querySelector('svg.cf-chart-svg');
    expect(svg).not.toBeNull();
    const card = container.querySelector('.cf-chart')!;
    fireEvent.click(card);
    expect(onEdit).not.toHaveBeenCalled();

    fireEvent.doubleClick(card);
    expect(onEdit).toHaveBeenCalledTimes(1);
    expect(onEdit).toHaveBeenCalledWith(chart);
  });
});
