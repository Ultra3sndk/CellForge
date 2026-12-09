/**
 * Lightweight SVG paints for the chart kinds CellForge edits.
 *
 * Not a charting library: enough ink for the grid overlay to show the data, and
 * to make a chart recognizable while the user moves or resizes it.
 */

import type { ChartModel, ChartType } from '@cellforge/model';
import type { ReactElement } from 'react';

import type { ResolvedSeries } from './chart-data.js';
import {
  bubbleRadius,
  ellipseSlicePath,
  obliqueOffset,
  radarPoint,
  radarPolygon,
  shade,
  surfaceBand,
  surfaceMesh,
} from './chart-geometry.js';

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
  const legendPos = chart.legendPosition ?? 'r';
  const hasXTitle = chart.xAxisTitle !== undefined && chart.xAxisTitle !== '';
  const hasYTitle = chart.yAxisTitle !== undefined && chart.yAxisTitle !== '';
  const isCombo = chart.comboSecondaryType !== undefined && series.length >= 2;
  const pad = {
    t: chart.title ? 28 : 12,
    r: isCombo ? 42 : 12,
    b: hasXTitle ? 40 : 28,
    l: hasYTitle ? 48 : 36,
  };
  if (chart.showLegend) {
    if (legendPos === 'r' || legendPos === 'tr') pad.r += 86;
    else if (legendPos === 'l') pad.l += 86;
    else if (legendPos === 't') pad.t += 20;
    else if (legendPos === 'b') pad.b += 20;
  }
  const plotW = Math.max(10, width - pad.l - pad.r);
  const plotH = Math.max(10, height - pad.t - pad.b);

  const legendCoords = (() => {
    switch (legendPos) {
      case 'l':
        return { x: 8, y: pad.t, horizontal: false };
      case 't':
        return { x: pad.l, y: chart.title ? 26 : 8, horizontal: true };
      case 'b':
        return { x: pad.l, y: height - 18, horizontal: true };
      case 'tr':
        return { x: width - pad.r + 8, y: 8, horizontal: false };
      case 'r':
      default:
        return { x: width - pad.r + 8, y: pad.t, horizontal: false };
    }
  })();

  return (
    <svg width={width} height={height} className="cf-chart-svg">
      <rect width={width} height={height} fill="#ffffff" />
      {chart.title ? (
        <text x={width / 2} y={18} textAnchor="middle" fontSize="13" fontWeight="600" fill="#1c1f23">
          {chart.title}
        </text>
      ) : null}
      {paint(chart, chart.type, series, pad.l, pad.t, plotW, plotH)}
      {hasXTitle ? (
        <text
          x={pad.l + plotW / 2}
          y={pad.t + plotH + 28}
          textAnchor="middle"
          fontSize="10"
          fill="#4a5568"
        >
          {chart.xAxisTitle}
        </text>
      ) : null}
      {hasYTitle ? (
        <text
          x={14}
          y={pad.t + plotH / 2}
          textAnchor="middle"
          fontSize="10"
          fill="#4a5568"
          transform={`rotate(-90 14 ${pad.t + plotH / 2})`}
        >
          {chart.yAxisTitle}
        </text>
      ) : null}
      {chart.showLegend
        ? legend(series, legendCoords.x, legendCoords.y, legendCoords.horizontal, plotW)
        : null}
    </svg>
  );
}

function paint(
  chart: ChartModel,
  type: ChartType,
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
): ReactElement {
  const view = chart.view3D;
  const grouping = chart.grouping ?? 'clustered';
  const showDataLabels = chart.showDataLabels === true;
  const trendline = chart.trendline === true;
  if (chart.comboSecondaryType !== undefined && series.length >= 2 && (type === 'col' || type === 'line')) {
    return comboChart(chart, series, x, y, w, h, grouping, showDataLabels);
  }
  switch (type) {
    case 'col':
      return view === undefined
        ? columns(series, x, y, w, h, false, grouping, showDataLabels, trendline)
        : columns3D(series, x, y, w, h, false, view);
    case 'bar':
      return view === undefined
        ? columns(series, x, y, w, h, true, grouping, showDataLabels, trendline)
        : columns3D(series, x, y, w, h, true, view);
    case 'line':
    case 'area':
      return view === undefined
        ? lines(series, x, y, w, h, type === 'area', grouping, showDataLabels, trendline)
        : lines3D(series, x, y, w, h, type === 'area', view);
    case 'pie':
      return view === undefined ? pie(series, x, y, w, h, false) : pie3D(series, x, y, w, h, view);
    case 'doughnut':
      return pie(series, x, y, w, h, true);
    case 'scatter':
      return scatter(series, x, y, w, h);
    case 'radar':
      return radar(series, x, y, w, h, chart.radarFilled === true);
    case 'bubble':
      return bubble(series, x, y, w, h);
    case 'surface':
      return view === undefined ? surfaceFlat(series, x, y, w, h) : surface3D(series, x, y, w, h);
  }
}

function linearRegression(values: readonly number[]): { slope: number; intercept: number } | undefined {
  const n = values.length;
  if (n < 2) return undefined;
  let sumX = 0;
  let sumY = 0;
  let sumXY = 0;
  let sumXX = 0;
  for (let i = 0; i < n; i += 1) {
    const v = values[i] ?? 0;
    sumX += i;
    sumY += v;
    sumXY += i * v;
    sumXX += i * i;
  }
  const denom = n * sumXX - sumX * sumX;
  if (denom === 0) return undefined;
  const slope = (n * sumXY - sumX * sumY) / denom;
  const intercept = (sumY - slope * sumX) / n;
  return { slope, intercept };
}

function formatLabel(value: number): string {
  if (!Number.isFinite(value)) return '';
  return Number.isInteger(value) ? String(value) : Number(value.toFixed(2)).toString();
}

function comboChart(
  chart: ChartModel,
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  grouping: 'clustered' | 'stacked' | 'percentStacked',
  showDataLabels: boolean,
): ReactElement {
  const hasExplicitSec = chart.series.some((s) => s.secondaryAxis === true);
  const primary: { entry: ResolvedSeries; colorIdx: number }[] = [];
  const secondary: { entry: ResolvedSeries; colorIdx: number }[] = [];
  series.forEach((entry, idx) => {
    const isSec = hasExplicitSec ? chart.series[idx]?.secondaryAxis === true : idx === series.length - 1;
    if (isSec) secondary.push({ entry, colorIdx: idx });
    else primary.push({ entry, colorIdx: idx });
  });
  if (primary.length === 0 || secondary.length === 0) {
    return columns(series, x, y, w, h, false, grouping, showDataLabels, false);
  }
  const cats = Math.max(1, ...series.map((s) => Math.max(s.categories.length, s.values.length)));
  const pVals = primary.flatMap((p) => p.entry.values);
  const pMin = chart.yAxisMin ?? Math.min(0, ...pVals);
  const pMax = chart.yAxisMax ?? Math.max(1, ...pVals);
  const pSpan = Math.max(1e-9, pMax - pMin);
  const mapPrimaryY = (v: number): number => {
    if (chart.yAxisLog === true && v > 0 && pMax > 0) {
      const lo = Math.log10(Math.max(1e-3, pMin > 0 ? pMin : 1));
      const hi = Math.log10(Math.max(10, pMax));
      const frac = Math.max(0, Math.min(1, (Math.log10(v) - lo) / Math.max(1e-6, hi - lo)));
      return y + h - frac * h;
    }
    return y + h - ((v - pMin) / pSpan) * h;
  };
  const sVals = secondary.flatMap((s) => s.entry.values);
  const sMin = Math.min(0, ...sVals);
  const sMax = Math.max(1, ...sVals);
  const sSpan = Math.max(1e-9, sMax - sMin);
  const mapSecY = (v: number): number => y + h - ((v - sMin) / sSpan) * h;
  const slot = w / cats;
  const barW = Math.max(4, slot / (primary.length + 1));
  const baselineY = mapPrimaryY(Math.max(pMin, 0));

  return (
    <g>
      <line x1={x} y1={y + h} x2={x + w} y2={y + h} stroke="#c5cad3" />
      <line x1={x} y1={y} x2={x} y2={y + h} stroke="#c5cad3" />
      <line x1={x + w} y1={y} x2={x + w} y2={y + h} stroke="#f58518" strokeDasharray="3 2" />
      <text x={x - 4} y={y + 8} textAnchor="end" fontSize="9" fill="#5b6470">{formatLabel(pMax)}</text>
      <text x={x - 4} y={y + h} textAnchor="end" fontSize="9" fill="#5b6470">{formatLabel(pMin)}</text>
      <text x={x + w + 4} y={y + 8} textAnchor="start" fontSize="9" fill="#c25e00">{formatLabel(sMax)}</text>
      <text x={x + w + 4} y={y + h} textAnchor="start" fontSize="9" fill="#c25e00">{formatLabel(sMin)}</text>
      {Array.from({ length: cats }, (_, cat) =>
        primary.map((p, idx) => {
          const val = p.entry.values[cat] ?? 0;
          const topY = mapPrimaryY(val);
          const bx = x + cat * slot + idx * barW + barW * 0.5;
          const bh = Math.max(1, Math.abs(baselineY - topY));
          return (
            <rect
              key={`p-${p.colorIdx}-${cat}`}
              x={bx}
              y={Math.min(topY, baselineY)}
              width={barW * 0.8}
              height={bh}
              fill={PALETTE[p.colorIdx % PALETTE.length]}
            />
          );
        }),
      )}
      {secondary.map((s) => {
        const pts = s.entry.values.map((v, cat) => ({
          px: x + cat * slot + slot / 2,
          py: mapSecY(v),
          raw: v,
        }));
        const color = PALETTE[s.colorIdx % PALETTE.length]!;
        return (
          <g key={`sec-${s.colorIdx}`}>
            <polyline
              points={pts.map((pt) => `${pt.px.toFixed(1)},${pt.py.toFixed(1)}`).join(' ')}
              fill="none"
              stroke={color}
              strokeWidth={2.2}
            />
            {pts.map((pt, idx) => (
              <g key={idx}>
                <circle cx={pt.px} cy={pt.py} r={3} fill={color} stroke="#ffffff" strokeWidth={1} />
                {showDataLabels ? (
                  <text x={pt.px} y={pt.py - 5} textAnchor="middle" fontSize="8.5" fill="#1c1f23">
                    {formatLabel(pt.raw)}
                  </text>
                ) : null}
              </g>
            ))}
          </g>
        );
      })}
    </g>
  );
}

function columns(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  horizontal: boolean,
  grouping: 'clustered' | 'stacked' | 'percentStacked',
  showDataLabels: boolean,
  trendline: boolean,
): ReactElement {
  const cats = Math.max(0, ...series.map((entry) => Math.max(entry.categories.length, entry.values.length)));
  const group = cats === 0 ? 1 : cats;
  const isStacked = grouping === 'stacked' || grouping === 'percentStacked';
  const catTotals = Array.from({ length: group }, (_, cat) =>
    series.reduce((acc, entry) => acc + Math.max(0, entry.values[cat] ?? 0), 0),
  );
  const max =
    grouping === 'percentStacked'
      ? 1
      : isStacked
        ? Math.max(1, ...catTotals)
        : Math.max(1, ...series.flatMap((entry) => entry.values));
  const elements: ReactElement[] = [];
  elements.push(
    <line key="axis" x1={x} y1={y + h} x2={x + w} y2={y + h} stroke="#c5cad3" />,
    <line key="axis-y" x1={x} y1={y} x2={x} y2={y + h} stroke="#c5cad3" />,
  );
  for (let cat = 0; cat < group; cat += 1) {
    const total = catTotals[cat] || 1;
    let stackOffset = 0;
    series.forEach((entry, seriesIndex) => {
      const rawValue = entry.values[cat] ?? 0;
      const value = grouping === 'percentStacked' ? Math.max(0, rawValue) / total : Math.max(0, rawValue);
      const color = PALETTE[seriesIndex % PALETTE.length]!;
      if (horizontal) {
        const slot = h / group;
        const barH = isStacked ? slot * 0.65 : slot / (series.length + 1);
        const top = isStacked ? y + cat * slot + (slot - barH) / 2 : y + cat * slot + seriesIndex * barH + barH / 2;
        const startX = isStacked ? x + (stackOffset / max) * w : x;
        const width = (value / max) * w;
        if (isStacked) stackOffset += value;
        elements.push(
          <rect
            key={`${seriesIndex}-${cat}`}
            x={startX}
            y={top}
            width={width}
            height={Math.max(2, isStacked ? barH : barH * 0.8)}
            fill={color}
          />,
        );
        if (showDataLabels) {
          elements.push(
            <text
              key={`lbl-${seriesIndex}-${cat}`}
              x={startX + width + 3}
              y={top + Math.max(2, isStacked ? barH : barH * 0.8) / 2 + 3}
              fontSize="9"
              fill="#1c1f23"
            >
              {grouping === 'percentStacked' ? `${Math.round(value * 100)}%` : formatLabel(rawValue)}
            </text>,
          );
        }
      } else {
        const slot = w / group;
        const barW = isStacked ? slot * 0.65 : slot / (series.length + 1);
        const left = isStacked ? x + cat * slot + (slot - barW) / 2 : x + cat * slot + seriesIndex * barW + barW / 2;
        const height = (value / max) * h;
        const bottomOffset = isStacked ? (stackOffset / max) * h : 0;
        if (isStacked) stackOffset += value;
        const barTop = y + h - bottomOffset - height;
        elements.push(
          <rect
            key={`${seriesIndex}-${cat}`}
            x={left}
            y={barTop}
            width={Math.max(2, isStacked ? barW : barW * 0.8)}
            height={height}
            fill={color}
          />,
        );
        if (showDataLabels) {
          elements.push(
            <text
              key={`lbl-${seriesIndex}-${cat}`}
              x={left + Math.max(2, isStacked ? barW : barW * 0.8) / 2}
              y={Math.max(y + 9, barTop - 3)}
              textAnchor="middle"
              fontSize="9"
              fill="#1c1f23"
            >
              {grouping === 'percentStacked' ? `${Math.round(value * 100)}%` : formatLabel(rawValue)}
            </text>,
          );
        }
      }
    });
  }
  if (trendline && !horizontal && !isStacked) {
    const slot = w / group;
    series.forEach((entry, seriesIndex) => {
      const fit = linearRegression(entry.values);
      if (fit === undefined) return;
      const color = PALETTE[seriesIndex % PALETTE.length]!;
      const x1 = x + slot / 2;
      const x2 = x + (group - 1) * slot + slot / 2;
      const y1 = y + h - (Math.max(0, fit.intercept) / max) * h;
      const y2 = y + h - (Math.max(0, fit.intercept + fit.slope * (entry.values.length - 1)) / max) * h;
      elements.push(
        <line
          key={`tl-${seriesIndex}`}
          x1={x1}
          y1={y1}
          x2={x2}
          y2={y2}
          stroke={color}
          strokeWidth={1.5}
          strokeDasharray="4 3"
        />,
      );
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
  grouping: 'clustered' | 'stacked' | 'percentStacked',
  showDataLabels: boolean,
  trendline: boolean,
): ReactElement {
  const cats = Math.max(1, ...series.map((entry) => entry.values.length));
  const isStacked = grouping === 'stacked' || grouping === 'percentStacked';
  const totals = Array.from({ length: cats }, (_, cat) =>
    series.reduce((acc, entry) => acc + Math.max(0, entry.values[cat] ?? 0), 0),
  );
  const cumulative = new Array<number>(cats).fill(0);
  const seriesYValues = series.map((entry) =>
    Array.from({ length: cats }, (_, cat) => {
      const raw = entry.values[cat] ?? 0;
      if (!isStacked) return raw;
      const share = grouping === 'percentStacked' ? Math.max(0, raw) / (totals[cat] || 1) : Math.max(0, raw);
      cumulative[cat] = (cumulative[cat] ?? 0) + share;
      return cumulative[cat]!;
    }),
  );
  const allVals = seriesYValues.flat();
  const max = grouping === 'percentStacked' ? 1 : Math.max(1, ...allVals);
  const min = isStacked ? 0 : Math.min(0, ...allVals);
  const span = max - min || 1;
  const elements: ReactElement[] = [
    <line key="axis" x1={x} y1={y + h} x2={x + w} y2={y + h} stroke="#c5cad3" />,
  ];
  series.forEach((entry, seriesIndex) => {
    const color = PALETTE[seriesIndex % PALETTE.length]!;
    const plotted = seriesYValues[seriesIndex]!;
    const coords = plotted.map((value, index) => ({
      px: x + (cats === 1 ? w / 2 : (index / (cats - 1)) * w),
      py: y + h - ((value - min) / span) * h,
      raw: entry.values[index] ?? 0,
    }));
    const points = coords.map((pt) => `${pt.px},${pt.py}`);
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
    if (showDataLabels) {
      coords.forEach((pt, idx) => {
        elements.push(
          <text
            key={`lbl-${seriesIndex}-${idx}`}
            x={pt.px}
            y={Math.max(y + 9, pt.py - 5)}
            textAnchor="middle"
            fontSize="9"
            fill="#1c1f23"
          >
            {formatLabel(pt.raw)}
          </text>,
        );
      });
    }
    if (trendline && !isStacked) {
      const fit = linearRegression(entry.values);
      if (fit !== undefined) {
        const y1 = y + h - ((fit.intercept - min) / span) * h;
        const y2 = y + h - ((fit.intercept + fit.slope * (entry.values.length - 1) - min) / span) * h;
        elements.push(
          <line
            key={`tl-${seriesIndex}`}
            x1={x}
            y1={y1}
            x2={x + w}
            y2={y2}
            stroke={color}
            strokeWidth={1.5}
            strokeDasharray="4 3"
          />,
        );
      }
    }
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

function radar(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  filled: boolean,
): ReactElement {
  const count = Math.max(3, ...series.map((entry) => entry.values.length));
  const max = Math.max(1, ...series.flatMap((entry) => entry.values));
  const labelRoom = 16;
  const cx = x + w / 2;
  const cy = y + h / 2;
  const radius = Math.max(8, Math.min(w, h) / 2 - labelRoom);
  const elements: ReactElement[] = [];
  for (let ring = 1; ring <= 4; ring += 1) {
    const points = Array.from({ length: count }, (_, index) => radarPoint(cx, cy, radius, index, count, ring / 4));
    elements.push(
      <polygon key={`ring${ring}`} points={toPoints(points)} fill="none" stroke="#dde1e8" />,
    );
  }
  const labels = series[0]?.categories ?? [];
  for (let index = 0; index < count; index += 1) {
    const end = radarPoint(cx, cy, radius, index, count, 1);
    const label = radarPoint(cx, cy, radius + 9, index, count, 1);
    elements.push(
      <line key={`spoke${index}`} x1={cx} y1={cy} x2={end.x} y2={end.y} stroke="#dde1e8" />,
      <text key={`label${index}`} x={label.x} y={label.y + 3} textAnchor="middle" fontSize="9" fill="#5b6470">
        {labels[index] ?? String(index + 1)}
      </text>,
    );
  }
  series.forEach((entry, seriesIndex) => {
    const color = PALETTE[seriesIndex % PALETTE.length]!;
    const points = toPoints(radarPolygon(entry.values, count, max, cx, cy, radius));
    elements.push(
      <polygon
        key={`s${seriesIndex}`}
        points={points}
        fill={filled ? color : 'none'}
        fillOpacity={filled ? 0.3 : 0}
        stroke={color}
        strokeWidth={2}
      />,
    );
  });
  return <g>{elements}</g>;
}

function bubble(series: ResolvedSeries[], x: number, y: number, w: number, h: number): ReactElement {
  const xs = series.flatMap((entry) => entry.xValues ?? entry.values.map((_, index) => index + 1));
  const ys = series.flatMap((entry) => entry.values);
  const sizes = series.flatMap((entry) => entry.sizes ?? entry.values);
  const maxSize = Math.max(0, ...sizes);
  const maxRadius = Math.max(6, Math.min(w, h) / 8);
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
      const xv = entry.xValues?.[index] ?? index + 1;
      const radius = bubbleRadius((entry.sizes ?? entry.values)[index] ?? 0, maxSize, maxRadius);
      if (radius <= 0) return;
      elements.push(
        <circle
          key={`${seriesIndex}-${index}`}
          cx={x + ((xv - minX) / (maxX - minX || 1)) * w}
          cy={y + h - ((value - minY) / (maxY - minY || 1)) * h}
          r={radius}
          fill={color}
          fillOpacity={0.6}
          stroke={color}
        />,
      );
    });
  });
  return <g>{elements}</g>;
}

function surfaceFlat(series: ResolvedSeries[], x: number, y: number, w: number, h: number): ReactElement {
  const rows = series.length;
  const cols = Math.max(1, ...series.map((entry) => entry.values.length));
  const flat = series.flatMap((entry) => entry.values);
  const min = Math.min(0, ...flat);
  const span = (Math.max(1, ...flat) - min) || 1;
  const elements: ReactElement[] = [];
  series.forEach((entry, row) => {
    for (let col = 0; col < cols; col += 1) {
      elements.push(
        <rect
          key={`${row}-${col}`}
          x={x + (col / cols) * w}
          y={y + (row / Math.max(1, rows)) * h}
          width={w / cols + 0.5}
          height={h / Math.max(1, rows) + 0.5}
          fill={surfaceBand(((entry.values[col] ?? min) - min) / span)}
        />,
      );
    }
  });
  return <g>{elements}</g>;
}

function surface3D(series: ResolvedSeries[], x: number, y: number, w: number, h: number): ReactElement {
  const quads = surfaceMesh(
    series.map((entry) => entry.values),
    { x, y, w, h },
  );
  if (quads.length === 0) return surfaceFlat(series, x, y, w, h);
  return (
    <g>
      {quads.map((quad, index) => (
        <polygon
          key={index}
          points={toPoints(quad.points)}
          fill={surfaceBand(quad.level)}
          stroke="#ffffff"
          strokeWidth={0.5}
        />
      ))}
    </g>
  );
}

function columns3D(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  horizontal: boolean,
  view: NonNullable<ChartModel['view3D']>,
): ReactElement {
  const { dx, dy } = obliqueOffset(view, w, h);
  const frontW = Math.max(10, w - dx);
  const frontH = Math.max(10, h + dy);
  const top = y - dy;
  const cats = Math.max(0, ...series.map((entry) => Math.max(entry.categories.length, entry.values.length)));
  const group = cats === 0 ? 1 : cats;
  const max = Math.max(1, ...series.flatMap((entry) => entry.values));
  const elements: ReactElement[] = [
    <polygon
      key="floor"
      points={`${x},${top + frontH} ${x + dx},${top + frontH + dy} ${x + frontW + dx},${top + frontH + dy} ${x + frontW},${top + frontH}`}
      fill="#eef0f4"
    />,
    <line key="axis" x1={x} y1={top + frontH} x2={x + frontW} y2={top + frontH} stroke="#c5cad3" />,
  ];
  for (let cat = 0; cat < group; cat += 1) {
    series.forEach((entry, seriesIndex) => {
      const value = Math.max(0, entry.values[cat] ?? 0) / max;
      const color = PALETTE[seriesIndex % PALETTE.length]!;
      const slot = (horizontal ? frontH : frontW) / group;
      const thick = slot / (series.length + 1);
      const offset = cat * slot + seriesIndex * thick + thick / 2;
      const bx = horizontal ? x : x + offset;
      const by = horizontal ? top + offset : top + frontH - value * frontH;
      const bw = horizontal ? Math.max(2, value * frontW) : Math.max(2, thick * 0.8);
      const bh = horizontal ? Math.max(2, thick * 0.8) : Math.max(2, value * frontH);
      elements.push(
        <g key={`${seriesIndex}-${cat}`}>
          <polygon
            points={`${bx},${by} ${bx + dx * 0.5},${by + dy * 0.5} ${bx + bw + dx * 0.5},${by + dy * 0.5} ${bx + bw},${by}`}
            fill={shade(color, 1.2)}
          />
          <polygon
            points={`${bx + bw},${by} ${bx + bw + dx * 0.5},${by + dy * 0.5} ${bx + bw + dx * 0.5},${by + bh + dy * 0.5} ${bx + bw},${by + bh}`}
            fill={shade(color, 0.75)}
          />
          <rect x={bx} y={by} width={bw} height={bh} fill={color} />
        </g>,
      );
    });
  }
  return <g>{elements}</g>;
}

function lines3D(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  filled: boolean,
  view: NonNullable<ChartModel['view3D']>,
): ReactElement {
  const { dx, dy } = obliqueOffset(view, w, h);
  const frontW = Math.max(10, w - dx);
  const frontH = Math.max(10, h + dy);
  const top = y - dy;
  const cats = Math.max(1, ...series.map((entry) => entry.values.length));
  const max = Math.max(1, ...series.flatMap((entry) => entry.values));
  const min = Math.min(0, ...series.flatMap((entry) => entry.values));
  const span = max - min || 1;
  const elements: ReactElement[] = [
    <line key="axis" x1={x} y1={top + frontH} x2={x + frontW} y2={top + frontH} stroke="#c5cad3" />,
  ];
  // Back-most series first (`series.length - 1`), shifted back along the oblique
  // depth vector (`dx > 0`, `dy < 0`), down to series 0 in front (`0, 0`).
  [...series.keys()].reverse().forEach((seriesIndex) => {
    const entry = series[seriesIndex]!;
    const color = PALETTE[seriesIndex % PALETTE.length]!;
    const step = series.length <= 1 ? 0 : seriesIndex / (series.length - 1);
    const sx = dx * step * 0.6;
    const sy = dy * step * 0.6;
    const front = entry.values.map((value, index) => ({
      x: x + (cats === 1 ? frontW / 2 : (index / (cats - 1)) * frontW),
      y: top + frontH - ((value - min) / span) * frontH,
    }));
    const ribbonDepth = Math.min(dx, 10) * 0.5;
    const ribbonDy = Math.max(dy, -10) * 0.5;
    const back = front.map((point) => ({ x: point.x + ribbonDepth, y: point.y + ribbonDy }));
    elements.push(
      <g key={seriesIndex} transform={`translate(${sx}, ${sy})`}>
        {filled ? (
          <polygon
            points={toPoints([...front, ...[...front].reverse().map((point) => ({ x: point.x, y: top + frontH }))])}
            fill={color}
            fillOpacity={0.45}
          />
        ) : null}
        <polygon points={toPoints([...front, ...[...back].reverse()])} fill={shade(color, 0.7)} />
        <polyline points={toPoints(front)} fill="none" stroke={color} strokeWidth={2} />
      </g>,
    );
  });
  return <g>{elements}</g>;
}

function pie3D(
  series: ResolvedSeries[],
  x: number,
  y: number,
  w: number,
  h: number,
  view: NonNullable<ChartModel['view3D']>,
): ReactElement {
  const values = series[0]?.values ?? [];
  const total = values.reduce((sum, value) => sum + Math.max(0, value), 0) || 1;
  const tilt = Math.min(0.85, Math.max(0.35, 1 - (view.rotX ?? 30) / 90));
  const radius = Math.max(6, Math.min(w / 2, h / (2 * tilt + 0.25)) - 4);
  const thickness = radius * 0.18 * ((view.depthPercent ?? 100) / 100);
  const cx = x + w / 2;
  const cy = y + h / 2 - thickness / 2;
  const slices: { start: number; end: number; color: string }[] = [];
  let angle = -Math.PI / 2;
  values.forEach((value, index) => {
    const next = angle + (Math.max(0, value) / total) * Math.PI * 2;
    slices.push({ start: angle, end: next, color: PALETTE[index % PALETTE.length]! });
    angle = next;
  });
  return (
    <g>
      {slices.map((slice, index) => (
        <path
          key={`side${index}`}
          d={ellipseSlicePath(cx, cy + thickness, radius, tilt, slice.start, slice.end)}
          fill={shade(slice.color, 0.7)}
        />
      ))}
      {slices.map((slice, index) => (
        <path
          key={`top${index}`}
          d={ellipseSlicePath(cx, cy, radius, tilt, slice.start, slice.end)}
          fill={slice.color}
        />
      ))}
    </g>
  );
}

function toPoints(points: readonly { x: number; y: number }[]): string {
  return points.map((point) => `${point.x.toFixed(1)},${point.y.toFixed(1)}`).join(' ');
}

function legend(
  series: ResolvedSeries[],
  x: number,
  y: number,
  horizontal: boolean,
  availableWidth: number,
): ReactElement {
  const step = horizontal && series.length > 0 ? Math.max(48, Math.min(96, availableWidth / series.length)) : 16;
  return (
    <g className="cf-chart-legend">
      {series.map((entry, index) => (
        <g
          key={entry.title + String(index)}
          transform={horizontal ? `translate(${x + index * step}, ${y})` : `translate(${x}, ${y + index * 16})`}
        >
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
  const sweep = end - start;
  if (sweep < 0.001) return '';
  if (sweep >= Math.PI * 2 - 0.001) {
    const ox1 = cx + Math.cos(start) * outer;
    const oy1 = cy + Math.sin(start) * outer;
    const oxMid = cx - Math.cos(start) * outer;
    const oyMid = cy - Math.sin(start) * outer;
    const outerCircle =
      `M ${ox1} ${oy1} A ${outer} ${outer} 0 1 1 ${oxMid} ${oyMid} ` +
      `A ${outer} ${outer} 0 1 1 ${ox1} ${oy1} Z`;
    if (inner <= 0) return outerCircle;
    const ix1 = cx + Math.cos(start) * inner;
    const iy1 = cy + Math.sin(start) * inner;
    const ixMid = cx - Math.cos(start) * inner;
    const iyMid = cy - Math.sin(start) * inner;
    return (
      `${outerCircle} M ${ix1} ${iy1} A ${inner} ${inner} 0 1 0 ${ixMid} ${iyMid} ` +
      `A ${inner} ${inner} 0 1 0 ${ix1} ${iy1} Z`
    );
  }
  const large = sweep > Math.PI ? 1 : 0;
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
