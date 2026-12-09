/**
 * Data connection dialogs: Import Queries (CSV / JSON / Web) and External Workbook Links.
 */

import {
  addQuery,
  cloneWorkbook,
  createQuery,
  listExternalLinks,
  listQueries,
  normalizeRange,
  parseRange,
  removeExternalLink,
  removeQuery,
  toCellKey,
  type QueryStepModel,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useRef, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

function useEscapeClose(onClose: () => void): void {
  const ref = useRef(onClose);
  ref.current = onClose;
  useEffect(() => {
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key !== 'Escape') return;
      event.preventDefault();
      ref.current();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);
}

/** Local data file selected via the native open dialog. */
export interface PickedDataFile {
  path: string;
  name: string;
  text: string;
}

/** Props of {@link QueriesDialog}. */
export interface QueriesDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  onClose(): void;
  onPickDataFile?(): Promise<PickedDataFile | null>;
  onCreateAndRun(workbookWithQuery: WorkbookModel, queryName: string): Promise<void>;
  onRefreshQuery(queryName: string): Promise<void>;
  onRefreshAll(): Promise<void>;
  onCommit(next: WorkbookModel): void;
}

/**
 * Renders the Import Queries manager dialog.
 */
export function QueriesDialog(props: QueriesDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const queries = listQueries(props.workbook);

  const [name, setName] = useState(`Query${String(queries.length + 1)}`);
  const [kind, setKind] = useState<'file' | 'web'>('file');
  const [location, setLocation] = useState('');
  const [format, setFormat] = useState<'csv' | 'json' | 'html'>('csv');
  const [targetSheet, setTargetSheet] = useState(`Query${String(queries.length + 1)}`);
  const [filterColumn, setFilterColumn] = useState('');
  const [filterValue, setFilterValue] = useState('');
  const [rowLimit, setRowLimit] = useState('');
  const [calcColName, setCalcColName] = useState('');
  const [calcColExpr, setCalcColExpr] = useState('');
  const [groupByCol, setGroupByCol] = useState('');
  const [groupAggCol, setGroupAggCol] = useState('');
  const [groupAggFn, setGroupAggFn] = useState<'sum' | 'count' | 'avg' | 'min' | 'max'>('sum');
  const [previewQueryName, setPreviewQueryName] = useState<string | undefined>(queries[0]?.name);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | undefined>(undefined);

  const chooseFile = async (): Promise<void> => {
    setError(undefined);
    if (props.onPickDataFile === undefined) return;
    try {
      const picked = await props.onPickDataFile();
      if (picked === null) return;
      setLocation(picked.path);
      if (/\.json$/i.test(picked.name)) setFormat('json');
      else if (/\.html?$/i.test(picked.name)) setFormat('html');
      else setFormat('csv');
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const createAndRun = async (): Promise<void> => {
    setError(undefined);
    setBusy(true);
    try {
      const steps: QueryStepModel[] = [];
      if (filterColumn.trim() !== '' && filterValue !== '') {
        steps.push({
          kind: 'filterRows',
          column: filterColumn.trim(),
          op: 'contains',
          value: filterValue,
        });
      }
      if (calcColName.trim() !== '' && calcColExpr.trim() !== '') {
        steps.push({
          kind: 'addColumn',
          name: calcColName.trim(),
          expression: calcColExpr.trim(),
        });
      }
      if (groupByCol.trim() !== '' && groupAggCol.trim() !== '') {
        steps.push({
          kind: 'groupBy',
          groupColumns: [groupByCol.trim()],
          aggregations: [
            {
              column: groupAggCol.trim(),
              op: groupAggFn,
              as: `${groupAggFn.toUpperCase()}_${groupAggCol.trim()}`,
            },
          ],
        });
      }
      if (rowLimit.trim() !== '') {
        const count = Number.parseInt(rowLimit.trim(), 10);
        if (Number.isInteger(count) && count > 0) {
          steps.push({ kind: 'keepRows', count });
        }
      }
      const next = cloneWorkbook(props.workbook);
      const query = createQuery({
        name: name.trim(),
        source: { kind, location: location.trim(), format },
        steps,
        load: { sheet: (targetSheet.trim() || name.trim()).slice(0, 31) },
      });
      addQuery(next, query);
      await props.onCreateAndRun(next, query.name);
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const refreshOne = async (queryName: string): Promise<void> => {
    setError(undefined);
    setBusy(true);
    try {
      await props.onRefreshQuery(queryName);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const refreshAll = async (): Promise<void> => {
    setError(undefined);
    setBusy(true);
    try {
      await props.onRefreshAll();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const drop = (queryName: string): void => {
    const next = cloneWorkbook(props.workbook);
    removeQuery(next, queryName);
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <form
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.queriesDialogTitle}
        onClick={(event) => event.stopPropagation()}
        onSubmit={(event) => {
          event.preventDefault();
          void createAndRun();
        }}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.queriesDialogTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.queryName}</span>
              <input value={name} onChange={(event) => setName(event.target.value)} required />
            </label>
            <label className="cf-field">
              <span>{props.copy.queryTargetSheet}</span>
              <input value={targetSheet} onChange={(event) => setTargetSheet(event.target.value)} required />
            </label>
            <label className="cf-field">
              <span>{props.copy.querySourceKind}</span>
              <select value={kind} onChange={(event) => setKind(event.target.value as 'file' | 'web')}>
                <option value="file">{props.copy.querySourceFile}</option>
                <option value="web">{props.copy.querySourceWeb}</option>
              </select>
            </label>
            <label className="cf-field">
              <span>{props.copy.queryFormat}</span>
              <select value={format} onChange={(event) => setFormat(event.target.value as 'csv' | 'json' | 'html')}>
                <option value="csv">CSV</option>
                <option value="json">JSON</option>
                <option value="html">HTML (Table)</option>
              </select>
            </label>
          </div>

          <label className="cf-field">
            <span>{props.copy.querySourceLocation}</span>
            <div className="cf-input-row">
              <input value={location} onChange={(event) => setLocation(event.target.value)} required />
              {kind === 'file' && props.onPickDataFile !== undefined ? (
                <button type="button" className="cf-button" onClick={() => void chooseFile()}>
                  {props.copy.queryChooseFile}
                </button>
              ) : null}
            </div>
          </label>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.queryFilterColumn}</span>
              <input value={filterColumn} onChange={(event) => setFilterColumn(event.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.queryFilterValue}</span>
              <input value={filterValue} onChange={(event) => setFilterValue(event.target.value)} />
            </label>
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.queryCalcColName}</span>
              <input value={calcColName} onChange={(event) => setCalcColName(event.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.queryCalcColExpr}</span>
              <input value={calcColExpr} onChange={(event) => setCalcColExpr(event.target.value)} />
            </label>
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.queryGroupByCol}</span>
              <input value={groupByCol} onChange={(event) => setGroupByCol(event.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.queryGroupAggCol}</span>
              <div className="cf-input-row">
                <input value={groupAggCol} onChange={(event) => setGroupAggCol(event.target.value)} />
                <select
                  aria-label={props.copy.queryGroupAggFn}
                  value={groupAggFn}
                  onChange={(event) =>
                    setGroupAggFn(event.target.value as 'sum' | 'count' | 'avg' | 'min' | 'max')
                  }
                >
                  <option value="sum">SUM</option>
                  <option value="count">COUNT</option>
                  <option value="avg">AVG</option>
                  <option value="min">MIN</option>
                  <option value="max">MAX</option>
                </select>
              </div>
            </label>
          </div>

          <label className="cf-field">
            <span>{props.copy.queryRowLimit}</span>
            <input
              type="number"
              min={1}
              value={rowLimit}
              onChange={(event) => setRowLimit(event.target.value)}
            />
          </label>

          {(() => {
            const activeQ =
              queries.find((q) => q.name === previewQueryName && q.loaded !== undefined) ??
              queries.find((q) => q.loaded !== undefined);
            if (activeQ?.loaded === undefined) return null;
            const target = props.workbook.sheets.find((s) => s.name === activeQ.loaded!.sheet);
            const parsed = parseRange(activeQ.loaded.range);
            if (target === undefined || parsed === undefined) return null;
            const bounds = normalizeRange(parsed);
            const maxR = Math.min(bounds.end.row, bounds.start.row + 5);
            const maxC = Math.min(bounds.end.col, bounds.start.col + 5);
            const rows: string[][] = [];
            for (let r = bounds.start.row; r <= maxR; r += 1) {
              const line: string[] = [];
              for (let c = bounds.start.col; c <= maxC; c += 1) {
                const cell = target.cells.get(toCellKey({ row: r, col: c }));
                line.push(cell?.v === undefined || cell.v === null ? '' : String(cell.v));
              }
              rows.push(line);
            }
            if (rows.length === 0) return null;
            return (
              <div className="cf-dialog-section">
                <h3>
                  {props.copy.queryPreviewTitle} — {activeQ.name} ({activeQ.loaded.sheet}!{activeQ.loaded.range})
                </h3>
                <div className="cf-query-preview-wrap">
                  <table className="cf-query-preview-table">
                    <thead>
                      <tr>
                        {rows[0]!.map((header, idx) => (
                          <th key={idx}>{header}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {rows.slice(1).map((line, rIdx) => (
                        <tr key={rIdx}>
                          {line.map((val, cIdx) => (
                            <td key={cIdx}>{val}</td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })()}

          <div className="cf-dialog-section">
            <h3>{props.copy.queryExisting}</h3>
            {queries.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {queries.map((query) => (
                  <div
                    key={query.name}
                    className="cf-dialog-item"
                    onClick={() => setPreviewQueryName(query.name)}
                  >
                    <div className="cf-dialog-item-info">
                      <strong>{query.name}</strong>
                      <span className="cf-dialog-item-meta">
                        {query.source.format.toUpperCase()} · {query.source.location} → {query.load.sheet}
                      </span>
                    </div>
                    <div className="cf-dialog-item-actions">
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        disabled={busy}
                        onClick={() => void refreshOne(query.name)}
                      >
                        {props.copy.dialogRefresh}
                      </button>
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        disabled={busy}
                        onClick={() => drop(query.name)}
                      >
                        {props.copy.dialogRemove}
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            )}
          </div>

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          {queries.length > 0 ? (
            <button
              type="button"
              className="cf-button"
              disabled={busy}
              onClick={() => void refreshAll()}
            >
              {props.copy.dialogRefreshAll}
            </button>
          ) : null}
          <button type="button" className="cf-button" onClick={props.onClose} disabled={busy}>
            {props.copy.dialogClose}
          </button>
          <button type="submit" className="cf-button cf-button-primary" disabled={busy}>
            {busy ? props.copy.dialogRunning : props.copy.queryCreate}
          </button>
        </footer>
      </form>
    </div>
  );
}

/** Props of {@link ExternalLinksDialog}. */
export interface ExternalLinksDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  onClose(): void;
  onRefreshLinkFromFile(linkId: string): Promise<void>;
  onCommit(next: WorkbookModel): void;
}

/**
 * Renders the External Workbook Links manager dialog.
 */
export function ExternalLinksDialog(props: ExternalLinksDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const links = listExternalLinks(props.workbook);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | undefined>(undefined);

  const refreshFromFile = async (linkId: string): Promise<void> => {
    setError(undefined);
    setBusy(true);
    try {
      await props.onRefreshLinkFromFile(linkId);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    } finally {
      setBusy(false);
    }
  };

  const drop = (linkId: string): void => {
    const next = cloneWorkbook(props.workbook);
    if (removeExternalLink(next, linkId)) props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-label={props.copy.externalLinksTitle}
        onClick={(event) => event.stopPropagation()}
      >
        <header className="cf-dialog-header">
          <h2>{props.copy.externalLinksTitle}</h2>
        </header>
        <div className="cf-dialog-body">
          {links.length === 0 ? (
            <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
          ) : (
            <div className="cf-dialog-list">
              {links.map((link, index) => {
                const cachedCount = link.cache.reduce((total, entry) => total + entry.cells.length, 0);
                return (
                  <div key={link.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>
                        [{index + 1}] {link.target}
                      </strong>
                      <span className="cf-dialog-item-meta">
                        {props.copy.externalLinkCached} : {cachedCount} ({link.sheetNames.length} sh.)
                      </span>
                    </div>
                    <div className="cf-dialog-item-actions">
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        disabled={busy}
                        onClick={() => void refreshFromFile(link.id)}
                      >
                        {props.copy.externalLinkPickSource}
                      </button>
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        disabled={busy}
                        onClick={() => drop(link.id)}
                      >
                        {props.copy.dialogRemove}
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          )}

          {error === undefined ? null : (
            <p className="cf-dialog-error" role="alert">
              {error}
            </p>
          )}
        </div>
        <footer className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose} disabled={busy}>
            {props.copy.dialogClose}
          </button>
        </footer>
      </div>
    </div>
  );
}
