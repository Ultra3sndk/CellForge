/**
 * Insert / edit chart dialog.
 */

import {
  EDITABLE_CHART_TYPES,
  type ChartLegendPosition,
  type ChartModel,
  type ChartType,
} from '@cellforge/model';
import { useMemo, useState, type ReactElement } from 'react';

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
}

/** Values the dialog collects. */
export interface ChartDialogDraft {
  type: ChartType;
  title: string;
  showLegend: boolean;
  legendPosition: ChartLegendPosition;
  dataRange: string;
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
  const typeLabels = useMemo(() => typeLabelsFor(props.copy), [props.copy]);

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onCancel}>
      <form
        className="cf-dialog"
        role="dialog"
        aria-label={editing ? props.copy.chartEdit : props.copy.chartInsert}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          props.onSubmit({ type, title, showLegend, legendPosition, dataRange });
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
  };
}
