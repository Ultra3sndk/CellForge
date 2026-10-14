/**
 * SVG output of the new chart kinds, rendered to a string.
 */

import { createChart, createEmptyWorkbook, setCellValue, type ChartType } from '@cellforge/model';
import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';

import { resolveChartData } from '../src/chart-data.js';
import { ChartSvg } from '../src/chart-svg.js';

function render(type: ChartType, options: { view3D?: boolean; radarFilled?: boolean; range?: string } = {}): string {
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
});
