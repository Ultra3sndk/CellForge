/**
 * Insert / edit chart dialog.
 */

import {
  EDITABLE_CHART_TYPES,
  supportsView3D,
  type ChartGrouping,
  type ChartLegendPosition,
  type ChartModel,
  type ChartType,
} from '@cellforge/model';
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

/** Props of {@link ChartDialog}. */
export interface ChartDialogProps {
  copy: GridCopy;
  /** Existing chart when editing; omitted when inserting. */
  chart?: ChartModel;
  /** A1 range prefilled from the selection. */
  initialRange: string;
  onCancel(): void;
  onSubmit(draft: ChartDialogDraft): void;
  /** Called when the user deletes the chart in edit mode. */
  onDelete?(): void;
}

/** Values the dialog collects. */
export interface ChartDialogDraft {
  type: ChartType;
  title: string;
  showLegend: boolean;
  legendPosition: ChartLegendPosition;
  dataRange: string;
  /** Draw and write the 3D variant (ignored for kinds without one). */
  view3D: boolean;
  /** Radar only: filled polygons. */
  radarFilled: boolean;
  /** Series stacking mode for col/bar/line/area charts. */
  grouping: ChartGrouping;
  /** Whether numeric values are drawn on top of series points. */
  showDataLabels: boolean;
  /** Whether a linear OLS regression trendline is drawn on series. */
  trendline: boolean;
  /** Combo secondary plot: render last series as a line on a secondary right Y axis. */
  comboSecondaryLine?: boolean;
  /** Optional X axis title. */
  xAxisTitle?: string;
  /** Optional Y axis title. */
  yAxisTitle?: string;
  /** Optional Y axis min bound. */
  yAxisMin?: number;
  /** Optional Y axis max bound. */
  yAxisMax?: number;
  /** Logarithmic scale on Y axis. */
  yAxisLog?: boolean;
}

function supportsGrouping(type: ChartType): boolean {
  return type === 'col' || type === 'bar' || type === 'line' || type === 'area';
}

function supportsTrendline(type: ChartType): boolean {
  return type === 'col' || type === 'bar' || type === 'line' || type === 'area' || type === 'scatter';
}

/**
 * Renders the chart insert/edit form.
 *
 * @param props Locale copy, initial values, and callbacks.
 * @returns The dialog.
 */
export function ChartDialog(props: ChartDialogProps): ReactElement {
  const editing = props.chart !== undefined;
  const [type, setType] = useState<ChartType>(props.chart?.type ?? 'col');
  const [title, setTitle] = useState(props.chart?.title ?? '');
  const [showLegend, setShowLegend] = useState(props.chart?.showLegend ?? true);
  const [legendPosition, setLegendPosition] = useState<ChartLegendPosition>(
    props.chart?.legendPosition ?? 'r',
  );
  const [dataRange, setDataRange] = useState(props.initialRange);
  const [view3D, setView3D] = useState(props.chart?.view3D !== undefined);
  const [radarFilled, setRadarFilled] = useState(props.chart?.radarFilled === true);
  const [grouping, setGrouping] = useState<ChartGrouping>(props.chart?.grouping ?? 'clustered');
  const [showDataLabels, setShowDataLabels] = useState(props.chart?.showDataLabels === true);
  const [trendline, setTrendline] = useState(props.chart?.trendline === true);
  const [comboSecondaryLine, setComboSecondaryLine] = useState(props.chart?.comboSecondaryType === 'line');
  const [xAxisTitle, setXAxisTitle] = useState(props.chart?.xAxisTitle ?? '');
  const [yAxisTitle, setYAxisTitle] = useState(props.chart?.yAxisTitle ?? '');
  const [yAxisMinText, setYAxisMinText] = useState(props.chart?.yAxisMin === undefined ? '' : String(props.chart.yAxisMin));
  const [yAxisMaxText, setYAxisMaxText] = useState(props.chart?.yAxisMax === undefined ? '' : String(props.chart.yAxisMax));
  const [yAxisLog, setYAxisLog] = useState(props.chart?.yAxisLog === true);
  const typeLabels = useMemo(() => typeLabelsFor(props.copy), [props.copy]);
  const onCancelRef = useRef(props.onCancel);
  onCancelRef.current = props.onCancel;

  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key !== 'Escape') return;
      event.preventDefault();
      onCancelRef.current();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onCancel}>
      <form
        className="cf-dialog"
        role="dialog"
        aria-label={editing ? props.copy.chartEdit : props.copy.chartInsert}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          const parsedMin = yAxisMinText.trim() === '' ? undefined : Number(yAxisMinText);
          const parsedMax = yAxisMaxText.trim() === '' ? undefined : Number(yAxisMaxText);
          const trimmedX = xAxisTitle.trim();
          const trimmedY = yAxisTitle.trim();
          const hasLog =
            yAxisLog && (type === 'col' || type === 'bar' || type === 'line' || type === 'area' || type === 'scatter');
          props.onSubmit({
            type,
            title,
            showLegend,
            legendPosition,
            dataRange,
            view3D: view3D && supportsView3D(type),
            radarFilled: radarFilled && type === 'radar',
            grouping: supportsGrouping(type) ? grouping : 'clustered',
            showDataLabels: showDataLabels && type !== 'surface',
            trendline: trendline && supportsTrendline(type),
            ...(comboSecondaryLine && type === 'col' ? { comboSecondaryLine: true } : {}),
            ...(trimmedX !== '' ? { xAxisTitle: trimmedX } : {}),
            ...(trimmedY !== '' ? { yAxisTitle: trimmedY } : {}),
            ...(parsedMin !== undefined && Number.isFinite(parsedMin) ? { yAxisMin: parsedMin } : {}),
            ...(parsedMax !== undefined && Number.isFinite(parsedMax) ? { yAxisMax: parsedMax } : {}),
            ...(hasLog ? { yAxisLog: true } : {}),
          });
        }}
      >
        <header className="cf-dialog-header">
          <h2>{editing ? props.copy.chartEdit : props.copy.chartInsert}</h2>
        </header>
        <div className="cf-dialog-body">
          <label className="cf-field">
            <span>{props.copy.chartType}</span>
            <select
              value={type}
              disabled={props.chart !== undefined && !props.chart.editable}
              onChange={(event) => setType(event.target.value as ChartType)}
            >
              {EDITABLE_CHART_TYPES.map((entry) => (
                <option key={entry} value={entry}>
                  {typeLabels[entry]}
                </option>
              ))}
            </select>
          </label>
          {supportsView3D(type) ? (
            <label className="cf-field cf-field-inline">
              <input type="checkbox" checked={view3D} onChange={(event) => setView3D(event.target.checked)} />
              <span>{props.copy.chart3D}</span>
            </label>
          ) : null}
          {type === 'radar' ? (
            <label className="cf-field cf-field-inline">
              <input
                type="checkbox"
                checked={radarFilled}
                onChange={(event) => setRadarFilled(event.target.checked)}
              />
              <span>{props.copy.chartRadarFilled}</span>
            </label>
          ) : null}
          {supportsGrouping(type) ? (
            <label className="cf-field">
              <span>{props.copy.chartGrouping}</span>
              <select value={grouping} onChange={(event) => setGrouping(event.target.value as ChartGrouping)}>
                <option value="clustered">{props.copy.chartGroupingClustered}</option>
                <option value="stacked">{props.copy.chartGroupingStacked}</option>
                <option value="percentStacked">{props.copy.chartGroupingPercentStacked}</option>
              </select>
            </label>
          ) : null}
          {type !== 'surface' ? (
            <label className="cf-field cf-field-inline">
              <input
                type="checkbox"
                checked={showDataLabels}
                onChange={(event) => setShowDataLabels(event.target.checked)}
              />
              <span>{props.copy.chartShowDataLabels}</span>
            </label>
          ) : null}
          {supportsTrendline(type) ? (
            <label className="cf-field cf-field-inline">
              <input
                type="checkbox"
                checked={trendline}
                onChange={(event) => setTrendline(event.target.checked)}
              />
              <span>{props.copy.chartTrendline}</span>
            </label>
          ) : null}
          {type === 'col' ? (
            <label className="cf-field cf-field-inline">
              <input
                type="checkbox"
                checked={comboSecondaryLine}
                onChange={(event) => setComboSecondaryLine(event.target.checked)}
              />
              <span>{props.copy.chartComboLine}</span>
            </label>
          ) : null}
          {type === 'col' || type === 'bar' || type === 'line' || type === 'area' || type === 'scatter' ? (
            <>
              <div className="cf-dialog-grid">
                <label className="cf-field">
                  <span>{props.copy.chartXAxisTitle}</span>
                  <input value={xAxisTitle} onChange={(e) => setXAxisTitle(e.target.value)} />
                </label>
                <label className="cf-field">
                  <span>{props.copy.chartYAxisTitle}</span>
                  <input value={yAxisTitle} onChange={(e) => setYAxisTitle(e.target.value)} />
                </label>
                <label className="cf-field">
                  <span>{props.copy.chartYAxisMin}</span>
                  <input type="number" step="any" value={yAxisMinText} onChange={(e) => setYAxisMinText(e.target.value)} />
                </label>
                <label className="cf-field">
                  <span>{props.copy.chartYAxisMax}</span>
                  <input type="number" step="any" value={yAxisMaxText} onChange={(e) => setYAxisMaxText(e.target.value)} />
                </label>
              </div>
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={yAxisLog} onChange={(e) => setYAxisLog(e.target.checked)} />
                <span>{props.copy.chartYAxisLog}</span>
              </label>
            </>
          ) : null}
          <label className="cf-field">
            <span>{props.copy.chartTitle}</span>
            <input value={title} onChange={(event) => setTitle(event.target.value)} />
          </label>
          <label className="cf-field">
            <span>{props.copy.chartDataRange}</span>
            <input value={dataRange} onChange={(event) => setDataRange(event.target.value)} required />
          </label>
          <label className="cf-field cf-field-inline">
            <input
              type="checkbox"
              checked={showLegend}
              onChange={(event) => setShowLegend(event.target.checked)}
            />
            <span>{props.copy.chartShowLegend}</span>
          </label>
          {showLegend ? (
            <label className="cf-field">
              <span>{props.copy.chartLegendPosition}</span>
              <select
                value={legendPosition}
                onChange={(event) => setLegendPosition(event.target.value as ChartLegendPosition)}
              >
                <option value="r">{props.copy.chartLegendRight}</option>
                <option value="tr">{props.copy.chartLegendTopRight}</option>
                <option value="l">{props.copy.chartLegendLeft}</option>
                <option value="t">{props.copy.chartLegendTop}</option>
                <option value="b">{props.copy.chartLegendBottom}</option>
              </select>
            </label>
          ) : null}
          {props.chart !== undefined && !props.chart.editable ? (
            <p className="cf-dialog-note">{props.copy.chartUnsupported}</p>
          ) : null}
        </div>
        <footer className="cf-dialog-footer">
          {editing && props.onDelete !== undefined ? (
            <button type="button" className="cf-button cf-button-danger" onClick={props.onDelete}>
              {props.copy.chartDelete}
            </button>
          ) : null}
          <button type="button" className="cf-button" onClick={props.onCancel}>
            {props.copy.chartCancel}
          </button>
          <button type="submit" className="cf-button cf-button-primary" disabled={dataRange.trim() === ''}>
            {editing ? props.copy.chartApply : props.copy.chartInsert}
          </button>
        </footer>
      </form>
    </div>
  );
}

function typeLabelsFor(copy: GridCopy): Record<ChartType, string> {
  return {
    col: copy.chartTypeCol,
    bar: copy.chartTypeBar,
    line: copy.chartTypeLine,
    pie: copy.chartTypePie,
    doughnut: copy.chartTypeDoughnut,
    area: copy.chartTypeArea,
    scatter: copy.chartTypeScatter,
    radar: copy.chartTypeRadar,
    bubble: copy.chartTypeBubble,
    surface: copy.chartTypeSurface,
  };
}
