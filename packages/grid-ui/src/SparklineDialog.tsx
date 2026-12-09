/**
 * Sparklines creation and management dialog.
 */

import {
  addSparkline,
  cloneWorkbook,
  createSparkline,
  removeSparkline,
  type SparklineType,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

/** Props of {@link SparklineDialog}. */
export interface SparklineDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialCell: string;
  initialRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

export function SparklineDialog(props: SparklineDialogProps): ReactElement {
  const onCloseRef = useRef(props.onClose);
  onCloseRef.current = props.onClose;
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        event.preventDefault();
        onCloseRef.current();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const [cell, setCell] = useState(props.initialCell || 'E2');
  const [dataRange, setDataRange] = useState(props.initialRange.includes(':') ? props.initialRange : 'A2:D2');
  const [type, setType] = useState<SparklineType>('line');
  const [color, setColor] = useState('#0B6E4F');
  const [negativeColor, setNegativeColor] = useState('#D14343');
  const [showMarkers, setShowMarkers] = useState(true);
  const [error, setError] = useState<string | undefined>(undefined);

  const existing = sheet?.sparklines ?? [];

  const insert = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      const spk = createSparkline({
        cell: cell.trim(),
        dataRange: dataRange.trim(),
        type,
        color,
        negativeColor,
        showMarkers: type === 'line' && showMarkers,
      });
      addSparkline(target, spk);
      props.onCommit(next);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const remove = (id: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    removeSparkline(target, id);
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-sparkline-title"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-sparkline-title">{props.copy.sparklineDialogTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.sparklineCell}</span>
              <input value={cell} onChange={(e) => setCell(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field">
              <span>{props.copy.sparklineDataRange}</span>
              <input value={dataRange} onChange={(e) => setDataRange(e.target.value)} spellCheck={false} />
            </label>
          </div>
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.sparklineType}</span>
              <select value={type} onChange={(e) => setType(e.target.value as SparklineType)}>
                <option value="line">{props.copy.sparklineTypeLine}</option>
                <option value="column">{props.copy.sparklineTypeColumn}</option>
                <option value="winLoss">{props.copy.sparklineTypeWinLoss}</option>
              </select>
            </label>
            <label className="cf-field">
              <span>{props.copy.sparklineColor}</span>
              <input type="color" value={color} onChange={(e) => setColor(e.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.sparklineNegColor}</span>
              <input type="color" value={negativeColor} onChange={(e) => setNegativeColor(e.target.value)} />
            </label>
            {type === 'line' ? (
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={showMarkers} onChange={(e) => setShowMarkers(e.target.checked)} />
                <span>{props.copy.sparklineMarkers}</span>
              </label>
            ) : null}
          </div>
          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
          <div className="cf-dialog-item-actions">
            <button type="button" className="cf-button cf-button-primary" onClick={insert}>
              {props.copy.sparklineAdd}
            </button>
          </div>

          <section className="cf-dialog-section">
            <h3>{props.copy.sparklineExisting}</h3>
            {existing.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {existing.map((spk) => (
                  <div key={spk.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>
                        {spk.cell} — {spk.type}
                      </strong>
                      <span className="cf-dialog-item-meta">{spk.dataRange}</span>
                    </div>
                    <button type="button" className="cf-button cf-button-sm" onClick={() => remove(spk.id)}>
                      {props.copy.dialogRemove}
                    </button>
                  </div>
                ))}
              </div>
            )}
          </section>
        </div>
        <div className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
        </div>
      </div>
    </div>
  );
}
