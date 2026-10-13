/**
 * Lightweight SVG paints for the chart kinds CellForge edits.
 *
 * Not a charting library: enough ink for the grid overlay to show the data, and
 * to make a chart recognizable while the user moves or resizes it.
 */

import type { ChartModel, ChartType } from '@cellforge/model';
import type { ReactElement } from 'react';

import type { ResolvedSeries } from './chart-data.js';

const PALETTE = ['#4c78a8', '#f58518', '#e45756', '#72b7b2', '#54a24b', '#eeca3b', '#b279a2'];

/** Props of {@link ChartSvg}. */
export interface ChartSvgProps {
  chart: ChartModel;
  series: ResolvedSeries[];
  width: number;
  height: number;
}

/**
 * Renders a chart as SVG.
 *
 * @param props Chart, resolved series, and pixel size.
 * @returns The SVG element, or a placeholder for unsupported kinds.
 */
export function ChartSvg(props: ChartSvgProps): ReactElement {
  const { chart, series, width, height } = props;
  if (!chart.editable || chart.type === undefined) {
    return (
      <svg width={width} height={height} className="cf-chart-svg">
        <rect width={width} height={height} fill="#f0f2f5" />
        <text x={width / 2} y={height / 2} textAnchor="middle" fill="#5b6470" fontSize="12">
          {chart.title ?? 'Chart'}
        </text>
      </svg>
    );
  }
  const pad = { t: chart.title ? 28 : 12, r: chart.showLegend ? 90 : 12, b: 28, l: 36 };
  const plotW = Math.max(10, width - pad.l - pad.r);
  const plotH = Math.max(10, height - pad.t - pad.b);

  return (
    <svg width={width} height={height} className="cf-chart-svg">
      <rect width={width} height={height} fill="#ffffff" />
      {chart.title ? (
        <text x={width / 2} y={18} textAnchor="middle" fontSize="13" fontWeight="600" fill="#1c1f23">
          {chart.title}
        </text>
      ) : null}
      {paint(chart.type, series, pad.l, pad.t, plotW, plotH)}
      {chart.showLegend ? legend(series, width - pad.r + 8, pad.t) : null}
    </svg>
  );
}

function paint(
  type: ChartType,
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
): ReactElement {
  switch (type) {
    case 'col':
      return columns(series, x, y, w, h, false);
    case 'bar':
      return columns(series, x, y, w, h, true);
    case 'line':
    case 'area':
      return lines(series, x, y, w, h, type === 'area');
    case 'pie':
    case 'doughnut':
      return pie(series, x, y, w, h, type === 'doughnut');
    case 'scatter':
      return scatter(series, x, y, w, h);
  }
}

function columns(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  horizontal: boolean,
): ReactElement {
  const cats = series[0]?.categories.length ?? 0;
  const max = Math.max(1, ...series.flatMap((entry) => entry.values));
  const group = cats === 0 ? 1 : cats;
  const elements: ReactElement[] = [];
  elements.push(
    <line key="axis" x1={x} y1={y + h} x2={x + w} y2={y + h} stroke="#c5cad3" />,
    <line key="axis-y" x1={x} y1={y} x2={x} y2={y + h} stroke="#c5cad3" />,
  );
  for (let cat = 0; cat < group; cat += 1) {
    series.forEach((entry, seriesIndex) => {
      const value = entry.values[cat] ?? 0;
      const color = PALETTE[seriesIndex % PALETTE.length]!;
      if (horizontal) {
        const slot = h / group;
        const barH = slot / (series.length + 1);
        const top = y + cat * slot + seriesIndex * barH + barH / 2;
        const width = (Math.max(0, value) / max) * w;
        elements.push(
          <rect key={`${seriesIndex}-${cat}`} x={x} y={top} width={width} height={Math.max(2, barH * 0.8)} fill={color} />,
        );
      } else {
        const slot = w / group;
        const barW = slot / (series.length + 1);
        const left = x + cat * slot + seriesIndex * barW + barW / 2;
        const height = (Math.max(0, value) / max) * h;
        elements.push(
          <rect
            key={`${seriesIndex}-${cat}`}
            x={left}
            y={y + h - height}
            width={Math.max(2, barW * 0.8)}
            height={height}
            fill={color}
          />,
        );
      }
    });
  }
  return <g>{elements}</g>;
}

function lines(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  filled: boolean,
): ReactElement {
  const cats = Math.max(1, series[0]?.values.length ?? 1);
  const max = Math.max(1, ...series.flatMap((entry) => entry.values));
  const min = Math.min(0, ...series.flatMap((entry) => entry.values));
  const span = max - min || 1;
  const elements: ReactElement[] = [
    <line key="axis" x1={x} y1={y + h} x2={x + w} y2={y + h} stroke="#c5cad3" />,
  ];
  series.forEach((entry, seriesIndex) => {
    const color = PALETTE[seriesIndex % PALETTE.length]!;
    const points = entry.values.map((value, index) => {
      const px = x + (cats === 1 ? w / 2 : (index / (cats - 1)) * w);
      const py = y + h - ((value - min) / span) * h;
      return `${px},${py}`;
    });
    if (filled) {
      elements.push(
        <polygon
          key={`a${seriesIndex}`}
          points={`${x},${y + h} ${points.join(' ')} ${x + w},${y + h}`}
          fill={color}
          opacity={0.35}
        />,
      );
    }
    elements.push(
      <polyline key={`l${seriesIndex}`} points={points.join(' ')} fill="none" stroke={color} strokeWidth={2} />,
    );
  });
  return <g>{elements}</g>;
}

function pie(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  doughnut: boolean,
): ReactElement {
  const values = series[0]?.values ?? [];
  const total = values.reduce((sum, value) => sum + Math.max(0, value), 0) || 1;
  const cx = x + w / 2;
  const cy = y + h / 2;
  const radius = Math.min(w, h) / 2 - 4;
  const inner = doughnut ? radius * 0.55 : 0;
  let angle = -Math.PI / 2;
  const elements: ReactElement[] = [];
  values.forEach((value, index) => {
    const slice = (Math.max(0, value) / total) * Math.PI * 2;
    const next = angle + slice;
    elements.push(
      <path
        key={index}
        d={arcPath(cx, cy, inner, radius, angle, next)}
        fill={PALETTE[index % PALETTE.length]}
      />,
    );
    angle = next;
  });
  return <g>{elements}</g>;
}

function scatter(series: ResolvedSeries[], x: number, y: number, w: number, h: number): ReactElement {
  const xs = series.flatMap((entry) => entry.xValues ?? entry.values.map((_, index) => index));
  const ys = series.flatMap((entry) => entry.values);
  const minX = Math.min(...xs, 0);
  const maxX = Math.max(...xs, 1);
  const minY = Math.min(...ys, 0);
  const maxY = Math.max(...ys, 1);
  const elements: ReactElement[] = [
    <line key="x" x1={x} y1={y + h} x2={x + w} y2={y + h} stroke="#c5cad3" />,
    <line key="y" x1={x} y1={y} x2={x} y2={y + h} stroke="#c5cad3" />,
  ];
  series.forEach((entry, seriesIndex) => {
    const color = PALETTE[seriesIndex % PALETTE.length]!;
    entry.values.forEach((value, index) => {
      const xv = entry.xValues?.[index] ?? index;
      const px = x + ((xv - minX) / (maxX - minX || 1)) * w;
      const py = y + h - ((value - minY) / (maxY - minY || 1)) * h;
      elements.push(<circle key={`${seriesIndex}-${index}`} cx={px} cy={py} r={4} fill={color} />);
    });
  });
  return <g>{elements}</g>;
}

function legend(series: ResolvedSeries[], x: number, y: number): ReactElement {
  return (
    <g>
      {series.map((entry, index) => (
        <g key={entry.title + String(index)} transform={`translate(${x}, ${y + index * 16})`}>
          <rect width={10} height={10} fill={PALETTE[index % PALETTE.length]} />
          <text x={14} y={9} fontSize="11" fill="#1c1f23">
            {entry.title}
          </text>
        </g>
      ))}
    </g>
  );
}

function arcPath(
  cx: number,
  cy: number,
  inner: number,
  outer: number,
  start: number,
  end: number,
): string {
  if (end - start < 0.001) return '';
  const large = end - start > Math.PI ? 1 : 0;
  const x1 = cx + Math.cos(start) * outer;
  const y1 = cy + Math.sin(start) * outer;
  const x2 = cx + Math.cos(end) * outer;
  const y2 = cy + Math.sin(end) * outer;
  if (inner <= 0) {
    return `M ${cx} ${cy} L ${x1} ${y1} A ${outer} ${outer} 0 ${large} 1 ${x2} ${y2} Z`;
  }
  const x3 = cx + Math.cos(end) * inner;
  const y3 = cy + Math.sin(end) * inner;
  const x4 = cx + Math.cos(start) * inner;
  const y4 = cy + Math.sin(start) * inner;
  return (
    `M ${x1} ${y1} A ${outer} ${outer} 0 ${large} 1 ${x2} ${y2} ` +
    `L ${x3} ${y3} A ${inner} ${inner} 0 ${large} 0 ${x4} ${y4} Z`
  );
}
