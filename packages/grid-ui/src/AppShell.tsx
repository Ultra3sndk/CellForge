/**
 * Application shell: the chrome around the grid.
 *
 * Owns the header, the formula bar, and the status bar. It receives the grid
 * handle from {@link CellForgeGrid} and drives it through that handle only, so
 * the chrome has no knowledge of Univer either.
 */

import { useCallback, useMemo, useRef, useState, type ReactElement } from 'react';

import { CellForgeGrid, type GridHandle, type SelectionSummary } from './CellForgeGrid.js';
import { copyFor, type GridLocale } from './i18n.js';

/** Props of {@link AppShell}. */
export interface AppShellProps {
  /** Locale of every string the shell renders. */
  locale: GridLocale;
  /** Application version, stamped on documents the shell creates. */
  appVersion: string;
  /** Name of the document shown in the header. */
  documentName: string;
  /** Whether the document has unsaved changes. */
  dirty: boolean;
  /** Receives the grid handle so menus can drive the grid. */
  onGridReady(handle: GridHandle): void;
  /** Called when the user asks to open a workbook. */
  onOpen(): void;
  /** Called when the user asks to save the current workbook. */
  onSave(): void;
  /** Called when the user asks to save under a new path. */
  onSaveAs(): void;
  /** Called when the user asks for a new workbook. */
  onNew(): void;
  /** Called when the user asks to import a CSV file. */
  onImportCsv(): void;
  /** Called when the user asks to export the active sheet as CSV. */
  onExportCsv(): void;
  /** Called on the first edit after a load or a save. */
  onDirtyChange(dirty: boolean): void;
  /** Features of the open document the application cannot keep on save. */
  warning?: string[];
  /** A one-line message about the last action, shown until dismissed. */
  notice?: string;
  /** Called when the user dismisses the notice. */
  onDismissNotice?(): void;
}

/**
 * Renders the shell.
 *
 * @param props Shell configuration and callbacks.
 * @returns The complete application surface.
 */
export function AppShell(props: AppShellProps): ReactElement {
  const copy = useMemo(() => copyFor(props.locale), [props.locale]);
  const handleRef = useRef<GridHandle | undefined>(undefined);
  const [summary, setSummary] = useState<SelectionSummary | undefined>(undefined);
  const [formulaText, setFormulaText] = useState('');
  const [status, setStatus] = useState<string | undefined>(undefined);

  const onReady = useCallback(
    (handle: GridHandle) => {
      handleRef.current = handle;
      props.onGridReady(handle);
    },
    [props],
  );

  const onSelectionChange = useCallback((next: SelectionSummary | undefined) => {
    setSummary(next);
    const handle = handleRef.current;
    setFormulaText(handle === undefined ? '' : handle.getActiveCellText());
  }, []);

  const commitFormula = useCallback(() => {
    const handle = handleRef.current;
    if (handle === undefined) return;
    handle.setActiveCellValue(formulaText);
  }, [formulaText]);

  return (
    <div className="cf-shell">
      <header className="cf-header">
        <div className="cf-identity">
          <span className="cf-logo" aria-hidden="true">
            CF
          </span>
          <span className="cf-document">
            {props.documentName}
            {props.dirty ? <span className="cf-dirty" title={copy.unsavedChanges} /> : null}
          </span>
        </div>
        <nav className="cf-actions">
          <button type="button" className="cf-button" onClick={props.onNew}>
            {copy.newWorkbook}
          </button>
          <button type="button" className="cf-button" onClick={props.onOpen}>
            {copy.open}
          </button>
          <button type="button" className="cf-button cf-button-primary" onClick={props.onSave}>
            {copy.save}
          </button>
          <button type="button" className="cf-button" onClick={props.onSaveAs}>
            {copy.saveAs}
          </button>
          <button type="button" className="cf-button" onClick={props.onImportCsv} title={copy.csvImportTitle}>
            {copy.importCsv}
          </button>
          <button type="button" className="cf-button" onClick={props.onExportCsv} title={copy.csvExportTitle}>
            {copy.exportCsv}
          </button>
        </nav>
      </header>

      {props.notice === undefined ? null : (
        <div className="cf-strip cf-strip-notice" role="status">
          <span>{props.notice}</span>
          <button
            type="button"
            className="cf-strip-close"
            onClick={props.onDismissNotice}
            aria-label={copy.dismiss}
          >
            ×
          </button>
        </div>
      )}

      {props.warning === undefined || props.warning.length === 0 ? null : (
        <div className="cf-strip cf-strip-warning" role="alert">
          <strong>{copy.compatibility} :</strong>
          <ul>
            {props.warning.map((line) => (
              <li key={line}>{line}</li>
            ))}
          </ul>
        </div>
      )}

      <div className="cf-formula-bar">
        <label className="cf-reference" aria-label={copy.cellReference}>
          <span className="cf-reference-value">{summary?.a1 ?? ''}</span>
        </label>
        <span className="cf-formula-sign" aria-hidden="true">
          fx
        </span>
        <input
          className="cf-formula-input"
          value={formulaText}
          placeholder={copy.formulaBarPlaceholder}
          spellCheck={false}
          onChange={(event) => setFormulaText(event.target.value)}
          onKeyDown={(event) => {
            if (event.key === 'Enter') {
              event.preventDefault();
              commitFormula();
            }
            if (event.key === 'Escape') {
              setFormulaText(handleRef.current?.getActiveCellText() ?? '');
            }
          }}
        />
      </div>

      <main className="cf-grid-host">
        <CellForgeGrid
          locale={props.locale}
          appVersion={props.appVersion}
          onReady={onReady}
          onSelectionChange={onSelectionChange}
          onDirtyChange={props.onDirtyChange}
        />
      </main>

      <footer className="cf-status">
        <span className="cf-status-message">{status ?? copy.statusEmpty}</span>
        <span className="cf-status-metrics">
          {summary === undefined || summary.count === 0 ? null : (
            <>
              <span>
                {copy.statusCount} : <strong>{summary.count}</strong>
              </span>
              {summary.numericCount > 0 ? (
                <>
                  <span>
                    {copy.statusSum} : <strong>{formatNumber(summary.sum)}</strong>
                  </span>
                  <span>
                    {copy.statusAverage} : <strong>{formatNumber(summary.average)}</strong>
                  </span>
                </>
              ) : null}
            </>
          )}
        </span>
      </footer>
    </div>
  );
}

/**
 * Formats an aggregate for display, keeping it short.
 *
 * @param value Number to render.
 * @returns A localized number with at most two decimals.
 */
function formatNumber(value: number): string {
  return new Intl.NumberFormat(undefined, { maximumFractionDigits: 2 }).format(value);
}
