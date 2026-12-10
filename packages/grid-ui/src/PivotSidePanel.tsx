/**
 * Interactive Excel-style Pivot Table side panel:
 * assign source fields to Rows / Columns / Values / Report Filters,
 * pick aggregations, filter page field values, configure numeric/date grouping,
 * and refresh in one click.
 */

import {
  addPivotCalculatedField,
  cloneWorkbook,
  createPivotDrillDownSheet,
  parsePivotSourceRange,
  pivotDistinctFieldValues,
  pivotFieldNames,
  refreshPivot,
  removePivotCalculatedField,
  resolvePivotSourceSheet,
  updatePivot,
  type PivotAggregation,
  type PivotRowGroupingModel,
  type PivotTableModel,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useMemo, useState, type ReactElement } from 'react';

import type { GridCopy } from './i18n.js';

const AGGREGATIONS: readonly PivotAggregation[] = ['sum', 'count', 'average', 'min', 'max', 'countNums'];

/** Props of {@link PivotSidePanel}. */
export interface PivotSidePanelProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  onClose(): void;
  onCommit(next: WorkbookModel, detailSheetName?: string): void;
}

/**
 * Renders the docked right-hand Pivot Table field list and configuration panel.
 */
export function PivotSidePanel(props: PivotSidePanelProps): ReactElement {
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const editablePivots = useMemo(
    () => (sheet?.pivots ?? []).filter((entry) => entry.editable),
    [sheet],
  );
  const [selectedId, setSelectedId] = useState<string>(() => editablePivots[0]?.id ?? '');

  useEffect(() => {
    if (!editablePivots.some((p) => p.id === selectedId)) {
      setSelectedId(editablePivots[0]?.id ?? '');
    }
  }, [editablePivots, selectedId]);

  const activePivot = editablePivots.find((p) => p.id === selectedId);
  const [draft, setDraft] = useState<PivotTableModel | undefined>(activePivot);
  const [calcName, setCalcName] = useState('');
  const [calcFormula, setCalcFormula] = useState('');

  useEffect(() => {
    setDraft(
      activePivot === undefined
        ? undefined
        : {
            ...activePivot,
            rowFields: [...activePivot.rowFields],
            colFields: [...activePivot.colFields],
            pageFields: [...activePivot.pageFields],
            dataFields: activePivot.dataFields.map((d) => ({ ...d })),
            ...(activePivot.pageFilterValues === undefined
              ? {}
              : {
                  pageFilterValues: Object.fromEntries(
                    Object.entries(activePivot.pageFilterValues).map(([k, v]) => [k, [...v]]),
                  ),
                }),
            ...(activePivot.rowGrouping === undefined ? {} : { rowGrouping: { ...activePivot.rowGrouping } }),
            ...(activePivot.calculatedFields === undefined
              ? {}
              : { calculatedFields: activePivot.calculatedFields.map((cf) => ({ ...cf })) }),
          },
    );
  }, [activePivot]);

  const allFields = useMemo(() => {
    if (sheet === undefined || draft === undefined) return [];
    const srcSheet = resolvePivotSourceSheet(props.workbook, draft, sheet);
    const srcRange = parsePivotSourceRange(draft.sourceRef);
    if (srcSheet === undefined || srcRange === undefined) return [];
    return pivotFieldNames(srcSheet, srcRange);
  }, [draft, props.workbook, sheet]);

  const pageDistinctMap = useMemo(() => {
    const map = new Map<string, string[]>();
    if (sheet === undefined || draft === undefined) return map;
    for (const pf of draft.pageFields) {
      map.set(pf, pivotDistinctFieldValues(props.workbook, sheet, draft, pf));
    }
    return map;
  }, [draft, props.workbook, sheet]);

  const toggleRole = (field: string, zone: 'row' | 'col' | 'page' | 'value'): void => {
    if (draft === undefined) return;
    const next: PivotTableModel = {
      ...draft,
      rowFields: [...draft.rowFields],
      colFields: [...draft.colFields],
      pageFields: [...draft.pageFields],
      dataFields: draft.dataFields.map((d) => ({ ...d })),
    };
    if (zone === 'row') {
      next.rowFields = next.rowFields.includes(field)
        ? next.rowFields.filter((f) => f !== field)
        : [...next.rowFields, field];
    } else if (zone === 'col') {
      next.colFields = next.colFields.includes(field)
        ? next.colFields.filter((f) => f !== field)
        : [...next.colFields, field];
    } else if (zone === 'page') {
      next.pageFields = next.pageFields.includes(field)
        ? next.pageFields.filter((f) => f !== field)
        : [...next.pageFields, field];
    } else {
      const exists = next.dataFields.some((d) => d.name === field);
      if (exists && next.dataFields.length > 1) {
        next.dataFields = next.dataFields.filter((d) => d.name !== field);
      } else if (!exists) {
        next.dataFields = [...next.dataFields, { name: field, aggregation: 'sum' }];
      }
    }
    setDraft(next);
  };

  const applyAndRefresh = (): void => {
    if (draft === undefined || sheet === undefined) return;
    const next = cloneWorkbook(props.workbook);
    const targetSheet = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (targetSheet === undefined) return;
    updatePivot(targetSheet, draft);
    refreshPivot(next, targetSheet, draft);
    props.onCommit(next);
  };

  const handleAddCalculatedField = (): void => {
    if (draft === undefined || calcName.trim() === '' || calcFormula.trim() === '') return;
    const nextDraft: PivotTableModel = {
      ...draft,
      rowFields: [...draft.rowFields],
      colFields: [...draft.colFields],
      pageFields: [...draft.pageFields],
      dataFields: draft.dataFields.map((d) => ({ ...d })),
      ...(draft.calculatedFields === undefined
        ? {}
        : { calculatedFields: draft.calculatedFields.map((cf) => ({ ...cf })) }),
    };
    addPivotCalculatedField(nextDraft, { name: calcName.trim(), formula: calcFormula.trim() });
    setDraft(nextDraft);
    setCalcName('');
    setCalcFormula('');
  };

  const handleRemoveCalculatedField = (name: string): void => {
    if (draft === undefined) return;
    const nextDraft: PivotTableModel = {
      ...draft,
      rowFields: [...draft.rowFields],
      colFields: [...draft.colFields],
      pageFields: [...draft.pageFields],
      dataFields: draft.dataFields.map((d) => ({ ...d })),
      ...(draft.calculatedFields === undefined
        ? {}
        : { calculatedFields: draft.calculatedFields.map((cf) => ({ ...cf })) }),
    };
    removePivotCalculatedField(nextDraft, name);
    setDraft(nextDraft);
  };

  const handleDrillDown = (): void => {
    if (draft === undefined || sheet === undefined) return;
    const next = cloneWorkbook(props.workbook);
    const targetSheet = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (targetSheet === undefined) return;
    updatePivot(targetSheet, draft);
    const detailSheet = createPivotDrillDownSheet(next, targetSheet, draft);
    next.activeSheet = next.sheets.length - 1;
    props.onCommit(next, detailSheet.name);
  };

  return (
    <aside className="cf-pivot-panel" aria-label={props.copy.pivotPanelTitle}>
      <header className="cf-pivot-panel-header">
        <h3>{props.copy.pivotPanelTitle}</h3>
        <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
          ×
        </button>
      </header>
      <div className="cf-pivot-panel-body">
        {draft === undefined ? (
          <p className="cf-dialog-note">{props.copy.pivotPanelEmpty}</p>
        ) : (
          <>
            {editablePivots.length > 1 ? (
              <label className="cf-field">
                <span>{props.copy.pivotPanelSelect}</span>
                <select value={selectedId} onChange={(e) => setSelectedId(e.target.value)}>
                  {editablePivots.map((p) => (
                    <option key={p.id} value={p.id}>
                      {p.name} ({p.location})
                    </option>
                  ))}
                </select>
              </label>
            ) : (
              <div className="cf-pivot-meta">
                <strong>{draft.name}</strong> · {draft.location}
              </div>
            )}

            <section className="cf-pivot-section">
              <h4>{props.copy.pivotPanelFields}</h4>
              <div className="cf-pivot-fields-list">
                {allFields.map((field) => (
                  <div key={field} className="cf-pivot-field-row">
                    <span className="cf-pivot-field-name">{field}</span>
                    <div className="cf-pivot-zone-pills">
                      <button
                        type="button"
                        className={`cf-zone-pill${draft.rowFields.includes(field) ? ' cf-zone-pill-on' : ''}`}
                        onClick={() => toggleRole(field, 'row')}
                        title={props.copy.pivotPanelRows}
                      >
                        R
                      </button>
                      <button
                        type="button"
                        className={`cf-zone-pill${draft.colFields.includes(field) ? ' cf-zone-pill-on' : ''}`}
                        onClick={() => toggleRole(field, 'col')}
                        title={props.copy.pivotPanelCols}
                      >
                        C
                      </button>
                      <button
                        type="button"
                        className={`cf-zone-pill${draft.dataFields.some((d) => d.name === field) ? ' cf-zone-pill-on' : ''}`}
                        onClick={() => toggleRole(field, 'value')}
                        title={props.copy.pivotPanelValues}
                      >
                        Σ
                      </button>
                      <button
                        type="button"
                        className={`cf-zone-pill${draft.pageFields.includes(field) ? ' cf-zone-pill-on' : ''}`}
                        onClick={() => toggleRole(field, 'page')}
                        title={props.copy.pivotPanelFilters}
                      >
                        F
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </section>

            <section className="cf-pivot-section">
              <h4>{props.copy.pivotPanelValues}</h4>
              {draft.dataFields.map((df, idx) => (
                <div key={`${df.name}-${idx}`} className="cf-pivot-data-row">
                  <span>{df.name}</span>
                  <select
                    value={df.aggregation}
                    onChange={(e) => {
                      const agg = e.target.value as PivotAggregation;
                      setDraft({
                        ...draft,
                        dataFields: draft.dataFields.map((item, i) => (i === idx ? { ...item, aggregation: agg } : item)),
                      });
                    }}
                  >
                    {AGGREGATIONS.map((agg) => (
                      <option key={agg} value={agg}>
                        {agg}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
            </section>

            {draft.pageFields.length > 0 ? (
              <section className="cf-pivot-section">
                <h4>{props.copy.pivotPanelFilters}</h4>
                {draft.pageFields.map((pf) => {
                  const distinct = pageDistinctMap.get(pf) ?? [];
                  const activeAllowed = draft.pageFilterValues?.[pf];
                  const selectedSet = new Set(activeAllowed === undefined || activeAllowed.length === 0 ? distinct : activeAllowed);
                  return (
                    <div key={pf} className="cf-pivot-filter-block">
                      <strong>{pf}</strong>
                      <div className="cf-filter-values">
                        {distinct.map((val) => (
                          <label key={val} className="cf-filter-check">
                            <input
                              type="checkbox"
                              checked={selectedSet.has(val)}
                              onChange={(e) => {
                                const nextSet = new Set(selectedSet);
                                if (e.target.checked) nextSet.add(val);
                                else nextSet.delete(val);
                                const nextMap = { ...(draft.pageFilterValues ?? {}) };
                                if (nextSet.size === distinct.length || nextSet.size === 0) {
                                  delete nextMap[pf];
                                } else {
                                  nextMap[pf] = [...nextSet];
                                }
                                setDraft({
                                  ...draft,
                                  ...(Object.keys(nextMap).length === 0 ? { pageFilterValues: undefined } : { pageFilterValues: nextMap }),
                                });
                              }}
                            />
                            <span>{val}</span>
                          </label>
                        ))}
                      </div>
                    </div>
                  );
                })}
              </section>
            ) : null}

            {draft.rowFields.length > 0 ? (
              <section className="cf-pivot-section">
                <h4>{props.copy.pivotPanelGrouping}</h4>
                <label className="cf-field">
                  <select
                    value={draft.rowGrouping?.kind ?? 'none'}
                    onChange={(e) => {
                      const val = e.target.value;
                      if (val === 'none') {
                        const next = { ...draft };
                        delete next.rowGrouping;
                        setDraft(next);
                      } else {
                        const grouping: PivotRowGroupingModel = {
                          field: draft.rowFields[0]!,
                          kind: val as PivotRowGroupingModel['kind'],
                          ...(val === 'numberStep' ? { step: draft.rowGrouping?.step ?? 10 } : {}),
                        };
                        setDraft({ ...draft, rowGrouping: grouping });
                      }
                    }}
                  >
                    <option value="none">{props.copy.pivotPanelGroupNone}</option>
                    <option value="numberStep">{props.copy.pivotPanelGroupStep}</option>
                    <option value="year">{props.copy.pivotPanelGroupYear}</option>
                    <option value="month">{props.copy.pivotPanelGroupMonth}</option>
                  </select>
                </label>
                {draft.rowGrouping?.kind === 'numberStep' ? (
                  <label className="cf-field">
                    <span>{props.copy.pivotPanelStepSize}</span>
                    <input
                      type="number"
                      min={1}
                      value={draft.rowGrouping.step ?? 10}
                      onChange={(e) => {
                        const step = Math.max(1, Number(e.target.value) || 10);
                        setDraft({
                          ...draft,
                          rowGrouping: { ...draft.rowGrouping!, step },
                        });
                      }}
                    />
                  </label>
                ) : null}
              </section>
            ) : null}

            <section className="cf-pivot-section">
              <h4>{props.copy.pivotCalcFieldsTitle}</h4>
              <label className="cf-field">
                <span>{props.copy.pivotCalcFieldName}</span>
                <input value={calcName} onChange={(e) => setCalcName(e.target.value)} />
              </label>
              <label className="cf-field">
                <span>{props.copy.pivotCalcFieldFormula}</span>
                <input value={calcFormula} onChange={(e) => setCalcFormula(e.target.value)} spellCheck={false} />
              </label>
              <button type="button" className="cf-button cf-button-sm" onClick={handleAddCalculatedField}>
                {props.copy.pivotCalcFieldAdd}
              </button>
              {(draft.calculatedFields ?? []).map((cf) => (
                <div key={cf.name} className="cf-pivot-data-row">
                  <span>
                    <strong>{cf.name}</strong> = {cf.formula}
                  </span>
                  <button
                    type="button"
                    className="cf-button cf-button-sm"
                    onClick={() => handleRemoveCalculatedField(cf.name)}
                  >
                    ×
                  </button>
                </div>
              ))}
            </section>

            <button type="button" className="cf-button cf-button-primary" onClick={applyAndRefresh}>
              {props.copy.pivotPanelApplyRefresh}
            </button>
            <button type="button" className="cf-button" onClick={handleDrillDown}>
              {props.copy.pivotDrillDownButton}
            </button>
          </>
        )}
      </div>
    </aside>
  );
}
