/**
 * SVG output of the new chart kinds, rendered to a string.
 */

import {
  createChart,
  createEmptyWorkbook,
  setCellValue,
  type ChartLegendPosition,
  type ChartModel,
  type ChartType,
} from '@cellforge/model';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';

import { resolveChartData } from '../src/chart-data.js';
import { ChartDialog } from '../src/ChartDialog.js';
import { ChartSvg } from '../src/chart-svg.js';
import { copyFor } from '../src/i18n.js';

function render(
  type: ChartType,
  options: {
    view3D?: boolean;
    radarFilled?: boolean;
    range?: string;
    legendPosition?: ChartLegendPosition;
  } = {},
): string {
  const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
  const sheet = workbook.sheets[0]!;
  const rows = [
    ['Cat', 'A', 'B', 'C'],
    ['r1', 3, 5, 2],
    ['r2', 6, 1, 4],
    ['r3', 2, 7, 6],
    ['r4', 8, 3, 1],
  ];
  rows.forEach((row, rowIndex) =>
    row.forEach((value, colIndex) => setCellValue(sheet, `${'ABCD'[colIndex]}${rowIndex + 1}`, value)),
  );
  const chart = createChart(sheet, {
    type,
    title: 'T',
    dataRange: options.range ?? 'A1:D5',
    ...(options.view3D === undefined ? {} : { view3D: options.view3D }),
    ...(options.radarFilled === undefined ? {} : { radarFilled: options.radarFilled }),
    ...(options.legendPosition === undefined ? {} : { legendPosition: options.legendPosition }),
  });
  return renderToStaticMarkup(
    createElement(ChartSvg, { chart, series: resolveChartData(workbook, sheet, chart), width: 400, height: 260 }),
  );
}

describe('ChartSvg new kinds', () => {
  it('draws a radar with rings, spokes and one polygon per series', () => {
    const svg = render('radar');
    expect((svg.match(/<polygon/g) ?? []).length).toBe(4 + 3);
    expect(svg).toContain('>r1<');
    expect(svg).toContain('fill="none"');
  });

  it('fills a filled radar', () => {
    const svg = render('radar', { radarFilled: true });
    expect(svg).toContain('fill-opacity="0.3"');
  });

  it('draws bubbles as translucent circles', () => {
    const svg = render('bubble');
    expect((svg.match(/<circle/g) ?? []).length).toBe(4 * 2);
    expect(svg).toContain('fill-opacity="0.6"');
  });

  it('draws a flat surface as a banded grid and a 3D surface as a mesh', () => {
    const flat = render('surface');
    expect((flat.match(/<rect/g) ?? []).length).toBeGreaterThanOrEqual(3 * 4);
    const mesh = render('surface', { view3D: true });
    expect((mesh.match(/<polygon/g) ?? []).length).toBe((3 - 1) * (4 - 1));
  });

  it('adds visible depth to 3D columns, lines, areas and pies', () => {
    const flatCol = render('col');
    const col3D = render('col', { view3D: true });
    expect(col3D.match(/<polygon/g)!.length).toBeGreaterThan(flatCol.match(/<polygon/g)?.length ?? 0);
    expect(render('line', { view3D: true })).toContain('<polygon');
    expect(render('area', { view3D: true })).toContain('fill-opacity="0.45"');
    const pie = render('pie', { view3D: true, range: 'A1:B5' });
    expect(pie).toContain(' A ');
    expect(pie.match(/<path/g)!.length).toBe(8);
  });

  it('draws horizontal 3D bars', () => {
    expect(render('bar', { view3D: true })).toContain('<polygon');
  });

  it('positions the legend according to chart.legendPosition (r, l, t, b, tr)', () => {
    const firstLegendTransform = (pos: ChartLegendPosition): string => {
      const svg = render('col', { legendPosition: pos });
      const legendBlock = /class="cf-chart-legend"[^>]*>([\s\S]*?)<\/g><\/svg>/.exec(svg)?.[1] ?? '';
      return /transform="translate\(([^)]+)\)"/.exec(legendBlock)?.[1] ?? '';
    };
    const right = firstLegendTransform('r');
    const left = firstLegendTransform('l');
    const top = firstLegendTransform('t');
    const bottom = firstLegendTransform('b');
    const topRight = firstLegendTransform('tr');

    expect(new Set([right, left, top, bottom, topRight]).size).toBe(5);
    expect(Number(left.split(',')[0])).toBeLessThan(Number(right.split(',')[0]));
    expect(Number(top.split(',')[1])).toBeLessThan(Number(bottom.split(',')[1]));
    expect(Number(topRight.split(',')[1])).toBeLessThan(Number(right.split(',')[1]));
  });

  it('draws a single 100% slice for pie, doughnut and 3D pie using two non-degenerate half arcs', () => {
    const singleSeries = [{ title: 'Only', categories: ['One'], values: [42] }];
    const baseChart = (type: ChartType, view3D?: boolean): ChartModel => ({
      id: 'single',
      type,
      showLegend: false,
      editable: true,
      series: [{ values: 'S!$A$1' }],
      anchor: { kind: 'oneCell', from: { col: 0, row: 0, colOff: 0, rowOff: 0 } },
      ...(view3D ? { view3D: { rotX: 30, rotY: 0 } } : {}),
    });

    for (const [type, is3D] of [
      ['pie', false],
      ['doughnut', false],
      ['pie', true],
    ] as const) {
      const svg = renderToStaticMarkup(
        createElement(ChartSvg, { chart: baseChart(type, is3D), series: singleSeries, width: 300, height: 220 }),
      );
      const paths = [...svg.matchAll(/<path[^>]*d="([^"]+)"/g)].map((m) => m[1]!);
      expect(paths.length, `${type} 3D=${String(is3D)}`).toBeGreaterThan(0);
      for (const d of paths) {
        expect((d.match(/ A /g) ?? []).length, `${type} half-arcs`).toBeGreaterThanOrEqual(2);
      }
    }
  });

  it('paints 3D lines back-to-front with back series shifted up and right (negative sy)', () => {
    const svg = render('line', { view3D: true });
    const plotOnly = svg.split('<g class="cf-chart-legend">')[0]!;
    const transforms = [...plotOnly.matchAll(/<g transform="translate\(([^,]+),\s*([^)]+)\)">/g)].map((m) => ({
      x: Number(m[1]),
      y: Number(m[2]),
    }));
    expect(transforms).toHaveLength(3);
    // Painted back-most first (`x > 0, y < 0`), down to front-most last (`0, 0`).
    expect(transforms[0]!.x).toBeGreaterThan(0);
    expect(transforms[0]!.y).toBeLessThan(0);
    expect(transforms[2]!.x).toBe(0);
    expect(transforms[2]!.y).toBe(0);
  });

  it('uses the maximum category count across all series when series have unequal lengths', () => {
    const chart: ChartModel = {
      id: 'unequal',
      type: 'col',
      showLegend: false,
      editable: true,
      series: [{ values: 'S!$A$1' }, { values: 'S!$B$1:$B$4' }],
      anchor: { kind: 'oneCell', from: { col: 0, row: 0, colOff: 0, rowOff: 0 } },
    };
    const svg = renderToStaticMarkup(
      createElement(ChartSvg, {
        chart,
        series: [
          { title: 'Short', categories: ['c1'], values: [5] },
          { title: 'Long', categories: ['c1', 'c2', 'c3', 'c4'], values: [2, 4, 6, 8] },
        ],
        width: 300,
        height: 200,
      }),
    );
    // 1 background rect + 4 categories * 2 series = 9 rects total.
    expect((svg.match(/<rect/g) ?? []).length).toBe(1 + 4 * 2);
  });

  it('exposes top-right legend option and delete action in ChartDialog edit mode with full i18n coverage', () => {
    const fr = copyFor('fr');
    const en = copyFor('en');
    expect(Object.keys(fr).sort()).toEqual(Object.keys(en).sort());
    for (const [key, value] of Object.entries(fr)) {
      expect(value.trim(), `fr.${key}`).not.toBe('');
      expect(en[key as keyof typeof en].trim(), `en.${key}`).not.toBe('');
    }
    expect(fr.searchMatchCase).not.toBe(en.searchMatchCase);
    expect(fr.searchEntireCell).not.toBe(en.searchEntireCell);
    expect(fr.chartDelete).not.toBe(en.chartDelete);

    const insertHtml = renderToStaticMarkup(
      createElement(ChartDialog, {
        copy: fr,
        initialRange: 'A1:B4',
        onCancel: () => undefined,
        onSubmit: () => undefined,
      }),
    );
    expect(insertHtml).toContain('value="tr"');
    expect(insertHtml).not.toContain(fr.chartDelete);

    const editChart: ChartModel = {
      id: 'edit-1',
      type: 'col',
      showLegend: true,
      legendPosition: 'tr',
      editable: true,
      series: [{ values: 'S!$A$1:$A$3' }],
      anchor: { kind: 'oneCell', from: { col: 0, row: 0, colOff: 0, rowOff: 0 } },
    };
    const editHtml = renderToStaticMarkup(
      createElement(ChartDialog, {
        copy: fr,
        chart: editChart,
        initialRange: 'A1:B4',
        onCancel: () => undefined,
        onSubmit: () => undefined,
        onDelete: () => undefined,
      }),
    );
    expect(editHtml).toContain('value="tr"');
    expect(editHtml).toContain(fr.chartDelete);
  });
});
