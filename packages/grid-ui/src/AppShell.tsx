/**
 * Application shell: the chrome around the grid.
 *
 * Owns the header, the formula bar, and the status bar. It receives the grid
 * handle from {@link CellForgeGrid} and drives it through that handle only, so
 * the chrome has no knowledge of Univer either.
 */

import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import { CellForgeGrid, type GridHandle, type SelectionSummary } from './CellForgeGrid.js';
import { copyFor, type GridLocale } from './i18n.js';
import type { FindPosition } from './search.js';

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
  /** Called when the user opens Page Setup & PDF Export. */
  onPageSetupPdf?(): void;
  /** Called on the first edit after a load or a save. */
  onDirtyChange(dirty: boolean): void;
  /** Called on every edit, including edits after the document is already dirty. */
  onDocumentEdit?(): void;
  /** Features of the open document the application cannot keep on save. */
  warning?: string[];
  /** A one-line message about the last action, shown until dismissed. */
  notice?: string;
  /** Called when the user dismisses the notice. */
  onDismissNotice?(): void;
  /**
   * Counter the application increments to ask for the search field.
   *
   * A counter rather than a flag, so that asking twice — the menu again, or the
   * shortcut again — brings the field back to the front instead of doing nothing.
   */
  findRequest?: number;
}

/**
 * Renders the shell.
 *
 * @param props Shell configuration and callbacks.
 * @returns The complete application surface.
 */
export function AppShell(props: AppShellProps): ReactElement {
  const { onGridReady } = props;
  const copy = useMemo(() => copyFor(props.locale), [props.locale]);
  const handleRef = useRef<GridHandle | undefined>(undefined);
  const [summary, setSummary] = useState<SelectionSummary | undefined>(undefined);
  const [formulaText, setFormulaText] = useState('');
  const [findOpen, setFindOpen] = useState(false);
  const [findQuery, setFindQuery] = useState('');
  const [findMatchCase, setFindMatchCase] = useState(false);
  const [findEntireCell, setFindEntireCell] = useState(false);
  const [findMessage, setFindMessage] = useState<string | undefined>(undefined);
  // Bumped on every request, and used as the field's key: remounting is what
  // puts the cursor back in a field that is already on screen.
  const [findEpoch, setFindEpoch] = useState(0);
  // The match the search is standing on, so that "next" moves on rather than
  // landing twice on the same cell.
  const findAnchorRef = useRef<FindPosition | undefined>(undefined);
  const lastFindRequest = useRef(props.findRequest);

  useEffect(() => {
    if (props.findRequest === undefined || props.findRequest === lastFindRequest.current) return;
    lastFindRequest.current = props.findRequest;
    setFindOpen(true);
    setFindEpoch((epoch) => epoch + 1);
  }, [props.findRequest]);

  // Switching documents invalidates any previous search anchor and result label.
  useEffect(() => {
    findAnchorRef.current = undefined;
    setFindMessage(undefined);
  }, [props.documentName]);

  const changeFindQuery = useCallback((text: string) => {
    setFindQuery(text);
    // A new query is a new search: keeping the old position would skip every
    // match before it, which is the one thing a search must not do.
    findAnchorRef.current = undefined;
    setFindMessage(undefined);
  }, []);

  const findNextMatch = useCallback(() => {
    const handle = handleRef.current;
    if (handle === undefined || findQuery === '') return;
    const found = handle.findNext(
      findQuery,
      { matchCase: findMatchCase, entireCell: findEntireCell },
      findAnchorRef.current,
    );
    if (found === undefined) {
      findAnchorRef.current = undefined;
      setFindMessage(copy.searchNoResult);
      return;
    }
    findAnchorRef.current = { sheetId: found.match.sheetId, row: found.match.row, col: found.match.col };
    const where = `${found.match.sheetName}!${found.match.a1}`;
    const rank = `${found.index}/${found.total}`;
    setFindMessage(`${where} (${rank})${found.wrapped ? ` · ${copy.searchWrapped}` : ''}`);
  }, [copy.searchNoResult, copy.searchWrapped, findEntireCell, findMatchCase, findQuery]);

  const onReady = useCallback(
    (handle: GridHandle) => {
      handleRef.current = handle;
      onGridReady(handle);
    },
    [onGridReady],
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
          {props.onPageSetupPdf === undefined ? null : (
            <button
              type="button"
              className="cf-button"
              onClick={props.onPageSetupPdf}
              title={copy.pageSetupTitle}
            >
              {copy.pageSetupPdfButton}
            </button>
          )}
          <button
            type="button"
            className="cf-button"
            onClick={() => handleRef.current?.insertChart()}
            title={copy.chartInsert}
          >
            {copy.chartInsert}
          </button>
        </nav>
      </header>

      {findOpen ? (
        <div className="cf-search" role="search" key={findEpoch}>
          <input
            className="cf-search-input"
            type="search"
            autoFocus
            value={findQuery}
            placeholder={copy.searchPlaceholder}
            aria-label={copy.search}
            spellCheck={false}
            onChange={(event) => changeFindQuery(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === 'Enter') {
                event.preventDefault();
                findNextMatch();
              }
              if (event.key === 'Escape') {
                event.preventDefault();
                setFindOpen(false);
              }
            }}
          />
          <button
            type="button"
            className="cf-button"
            onClick={findNextMatch}
            disabled={findQuery === ''}
          >
            {copy.searchNext}
          </button>
          <label className="cf-search-option">
            <input
              type="checkbox"
              checked={findMatchCase}
              onChange={(event) => {
                setFindMatchCase(event.target.checked);
                findAnchorRef.current = undefined;
                setFindMessage(undefined);
              }}
            />
            <span>{copy.searchMatchCase}</span>
          </label>
          <label className="cf-search-option">
            <input
              type="checkbox"
              checked={findEntireCell}
              onChange={(event) => {
                setFindEntireCell(event.target.checked);
                findAnchorRef.current = undefined;
                setFindMessage(undefined);
              }}
            />
            <span>{copy.searchEntireCell}</span>
          </label>
          <span className="cf-search-status" role="status">
            {findMessage ?? ''}
          </span>
          <button
            type="button"
            className="cf-strip-close"
            onClick={() => setFindOpen(false)}
            aria-label={copy.searchClose}
          >
            ×
          </button>
        </div>
      ) : null}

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
          {...(props.onDocumentEdit === undefined ? {} : { onDocumentEdit: props.onDocumentEdit })}
        />
      </main>

      <footer className="cf-status">
        <span className="cf-status-message">{copy.statusEmpty}</span>
        <span className="cf-status-metrics">
          {summary === undefined || summary.count === 0 ? null : (
            <>
              <span>
                {copy.statusCount} : <strong>{summary.count}</strong>
              </span>
              {summary.numericCount > 0 ? (
                <>
                  <span>
                    {copy.statusSum} : <strong>{formatNumber(summary.sum, props.locale)}</strong>
                  </span>
                  <span>
                    {copy.statusAverage} : <strong>{formatNumber(summary.average, props.locale)}</strong>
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
 * @param locale Interface locale.
 * @returns A localized number with at most two decimals.
 */
function formatNumber(value: number, locale: GridLocale): string {
  return new Intl.NumberFormat(locale === 'en' ? 'en-US' : 'fr-FR', {
    maximumFractionDigits: 2,
  }).format(value);
}
