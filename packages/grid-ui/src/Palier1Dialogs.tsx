/**
 * Palier 1 dialogs ("Excel du quotidien"):
 * - SortFilterDialog (multi-key sort & AutoFilter)
 * - ConditionalFormatDialog (12 MFC rule kinds)
 * - DataValidationDialog (list, whole, decimal, date, textLength, custom)
 * - NameManagerDialog (workbook & sheet defined names)
 * - HyperlinkDialog (add/edit/remove/open hyperlinks)
 * - PasteSpecialDialog (9 paste special modes)
 * - DataToolsDialog (Remove Duplicates + Text to Columns with live preview)
 */

import {
  addConditionalFormat,
  addDataValidation,
  applySheetFilter,
  cellDisplayText,
  clearSheetFilter,
  cloneWorkbook,
  columnIndexToName,
  createConditionalFormatRule,
  createDataValidation,
  deleteDefinedName,
  getDistinctColumnValues,
  getUsedRange,
  listDefinedNames,
  listSheetHyperlinks,
  parseRangeOrCell,
  pasteSpecialRange,
  removeCellHyperlink,
  removeConditionalFormat,
  removeDataValidation,
  removeDuplicateRows,
  setCellHyperlink,
  sortSheetRange,
  textToColumns,
  toCellKey,
  upsertDefinedName,
  formatRangeA1,
  type ConditionalFormatIconSet,
  type ConditionalFormatOperator,
  type ConditionalFormatRuleKind,
  type DataValidationOperator,
  type DataValidationType,
  type PasteSpecialMode,
  type SortKey,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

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

const CF_KINDS: readonly ConditionalFormatRuleKind[] = [
  'cellIs',
  'containsText',
  'notContainsText',
  'beginsWith',
  'endsWith',
  'duplicateValues',
  'uniqueValues',
  'top10',
  'aboveAverage',
  'dataBar',
  'colorScale',
  'iconSet',
];

const CF_OPERATORS: readonly ConditionalFormatOperator[] = [
  'greaterThan',
  'greaterThanOrEqual',
  'lessThan',
  'lessThanOrEqual',
  'equal',
  'notEqual',
  'between',
  'notBetween',
];

const DV_TYPES: readonly DataValidationType[] = ['list', 'whole', 'decimal', 'date', 'textLength', 'custom'];

const DV_OPERATORS: readonly DataValidationOperator[] = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'greaterThanOrEqual',
  'lessThan',
  'lessThanOrEqual',
];

function cfKindLabel(copy: GridCopy, kind: ConditionalFormatRuleKind): string {
  switch (kind) {
    case 'cellIs':
      return copy.cfKindCellIs;
    case 'containsText':
      return copy.cfKindContainsText;
    case 'notContainsText':
      return copy.cfKindNotContainsText;
    case 'beginsWith':
      return copy.cfKindBeginsWith;
    case 'endsWith':
      return copy.cfKindEndsWith;
    case 'duplicateValues':
      return copy.cfKindDuplicate;
    case 'uniqueValues':
      return copy.cfKindUnique;
    case 'top10':
      return copy.cfKindTop10;
    case 'aboveAverage':
      return copy.cfKindAboveAverage;
    case 'dataBar':
      return copy.cfKindDataBar;
    case 'colorScale':
      return copy.cfKindColorScale;
    case 'iconSet':
      return copy.cfKindIconSet;
    case 'expression':
      return copy.cfKindCellIs;
  }
}

function operatorLabel(copy: GridCopy, op: ConditionalFormatOperator | DataValidationOperator): string {
  switch (op) {
    case 'greaterThan':
      return copy.opGreaterThan;
    case 'greaterThanOrEqual':
      return copy.opGreaterThanOrEqual;
    case 'lessThan':
      return copy.opLessThan;
    case 'lessThanOrEqual':
      return copy.opLessThanOrEqual;
    case 'equal':
      return copy.opEqual;
    case 'notEqual':
      return copy.opNotEqual;
    case 'between':
      return copy.opBetween;
    case 'notBetween':
      return copy.opNotBetween;
  }
}

function dvTypeLabel(copy: GridCopy, type: DataValidationType): string {
  switch (type) {
    case 'list':
      return copy.dvTypeList;
    case 'whole':
      return copy.dvTypeWhole;
    case 'decimal':
      return copy.dvTypeDecimal;
    case 'date':
      return copy.dvTypeDate;
    case 'textLength':
      return copy.dvTypeTextLength;
    case 'custom':
      return copy.dvTypeCustom;
  }
}

// ---------------------------------------------------------------------------
// 1. Sort & AutoFilter Dialog
// ---------------------------------------------------------------------------

/** Props of {@link SortFilterDialog}. */
export interface SortFilterDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

export function SortFilterDialog(props: SortFilterDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const defaultRange = useMemo(() => {
    if (props.initialRange.includes(':')) return props.initialRange;
    if (sheet?.autoFilter !== undefined) return formatRangeA1(sheet.autoFilter);
    const used = sheet === undefined ? undefined : getUsedRange(sheet);
    return used === undefined ? 'A1:C10' : formatRangeA1(used);
  }, [props.initialRange, sheet]);

  const [rangeText, setRangeText] = useState(defaultRange);
  const [hasHeader, setHasHeader] = useState(true);
  const parsedRange = useMemo(() => parseRangeOrCell(rangeText), [rangeText]);
  const columnOptions = useMemo(() => {
    if (parsedRange === undefined) return [0];
    const cols: number[] = [];
    for (let c = parsedRange.start.col; c <= parsedRange.end.col; c += 1) cols.push(c);
    return cols;
  }, [parsedRange]);

  const [keys, setKeys] = useState<SortKey[]>(() => [{ column: columnOptions[0] ?? 0, direction: 'asc' }]);
  const [filterCol, setFilterCol] = useState<number>(() => columnOptions[0] ?? 0);
  const distinctValues = useMemo(() => {
    if (sheet === undefined || parsedRange === undefined) return [];
    return getDistinctColumnValues(sheet, parsedRange, filterCol);
  }, [sheet, parsedRange, filterCol]);
  const [checkedValues, setCheckedValues] = useState<Set<string>>(() => new Set(distinctValues));
  const [error, setError] = useState<string | undefined>(undefined);

  useEffect(() => {
    setCheckedValues(new Set(distinctValues));
  }, [distinctValues]);

  const headerName = (col: number): string => {
    const letter = columnIndexToName(col);
    if (!hasHeader || sheet === undefined || parsedRange === undefined) return letter;
    const cell = sheet.cells.get(toCellKey({ row: parsedRange.start.row, col }));
    const label = cell === undefined ? '' : cellDisplayText(cell);
    return label === '' ? letter : `${letter} (${label})`;
  };

  const runSort = (): void => {
    setError(undefined);
    if (parsedRange === undefined) {
      setError(rangeText);
      return;
    }
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    sortSheetRange(target, parsedRange, { keys, hasHeader });
    props.onCommit(next);
    props.onClose();
  };

  const runFilter = (): void => {
    setError(undefined);
    if (parsedRange === undefined) {
      setError(rangeText);
      return;
    }
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    applySheetFilter(target, parsedRange, [
      { column: filterCol, predicate: { kind: 'values', allowed: [...checkedValues] } },
    ]);
    props.onCommit(next);
    props.onClose();
  };

  const runClearFilter = (): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    clearSheetFilter(target, true);
    props.onCommit(next);
    props.onClose();
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-sort-filter-title"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-sort-filter-title">{props.copy.sortFilterTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.sortRangeLabel}</span>
              <input value={rangeText} onChange={(e) => setRangeText(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field cf-field-inline">
              <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} />
              <span>{props.copy.sortHasHeader}</span>
            </label>
          </div>

          <section className="cf-dialog-section">
            <h3>{props.copy.sortSectionTitle}</h3>
            {keys.map((key, idx) => (
              <div key={idx} className="cf-dialog-grid">
                <label className="cf-field">
                  <span>{props.copy.sortColumnLabel}</span>
                  <select
                    value={key.column}
                    onChange={(e) => {
                      const col = Number(e.target.value);
                      setKeys((prev) => prev.map((item, i) => (i === idx ? { ...item, column: col } : item)));
                    }}
                  >
                    {columnOptions.map((c) => (
                      <option key={c} value={c}>
                        {headerName(c)}
                      </option>
                    ))}
                  </select>
                </label>
                <label className="cf-field">
                  <span>{props.copy.sortSectionTitle}</span>
                  <select
                    value={key.direction}
                    onChange={(e) => {
                      const direction = e.target.value === 'desc' ? 'desc' : 'asc';
                      setKeys((prev) => prev.map((item, i) => (i === idx ? { ...item, direction } : item)));
                    }}
                  >
                    <option value="asc">{props.copy.sortDirectionAsc}</option>
                    <option value="desc">{props.copy.sortDirectionDesc}</option>
                  </select>
                </label>
              </div>
            ))}
            <div className="cf-dialog-item-actions">
              <button
                type="button"
                className="cf-button cf-button-sm"
                onClick={() => setKeys((prev) => [...prev, { column: columnOptions[0] ?? 0, direction: 'asc' }])}
              >
                {props.copy.sortAddLevel}
              </button>
              <button type="button" className="cf-button cf-button-sm cf-button-primary" onClick={runSort}>
                {props.copy.sortApply}
              </button>
            </div>
          </section>

          <section className="cf-dialog-section">
            <h3>{props.copy.filterSectionTitle}</h3>
            <label className="cf-field">
              <span>{props.copy.filterColumnLabel}</span>
              <select value={filterCol} onChange={(e) => setFilterCol(Number(e.target.value))}>
                {columnOptions.map((c) => (
                  <option key={c} value={c}>
                    {headerName(c)}
                  </option>
                ))}
              </select>
            </label>
            <div className="cf-dialog-list">
              <label className="cf-filter-check">
                <input
                  type="checkbox"
                  checked={distinctValues.length > 0 && checkedValues.size === distinctValues.length}
                  onChange={(e) => setCheckedValues(e.target.checked ? new Set(distinctValues) : new Set())}
                />
                <span>{props.copy.filterSelectAll}</span>
              </label>
              {distinctValues.map((val) => (
                <label key={val === '' ? '__blank__' : val} className="cf-filter-check">
                  <input
                    type="checkbox"
                    checked={checkedValues.has(val)}
                    onChange={(e) => {
                      const next = new Set(checkedValues);
                      if (e.target.checked) next.add(val);
                      else next.delete(val);
                      setCheckedValues(next);
                    }}
                  />
                  <span>{val === '' ? props.copy.filterBlankValue : val}</span>
                </label>
              ))}
            </div>
            <div className="cf-dialog-item-actions">
              <button type="button" className="cf-button cf-button-sm" onClick={runClearFilter}>
                {props.copy.filterClear}
              </button>
              <button type="button" className="cf-button cf-button-sm cf-button-primary" onClick={runFilter}>
                {props.copy.filterApply}
              </button>
            </div>
          </section>

          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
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

// ---------------------------------------------------------------------------
// 2. Conditional Formatting Dialog
// ---------------------------------------------------------------------------

/** Props of {@link ConditionalFormatDialog}. */
export interface ConditionalFormatDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

export function ConditionalFormatDialog(props: ConditionalFormatDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const [sqref, setSqref] = useState(props.initialRange || 'A1:B10');
  const [kind, setKind] = useState<ConditionalFormatRuleKind>('cellIs');
  const [operator, setOperator] = useState<ConditionalFormatOperator>('greaterThan');
  const [formula1, setFormula1] = useState('0');
  const [formula2, setFormula2] = useState('100');
  const [fillColor, setFillColor] = useState('#D9EAD3');
  const [textColor, setTextColor] = useState('#1E4620');
  const [bold, setBold] = useState(true);
  const [dataBarColor, setDataBarColor] = useState('#638EC6');
  const [scalePreset, setScalePreset] = useState<'ryg' | 'gyr' | 'wb'>('ryg');
  const [iconSet, setIconSet] = useState<ConditionalFormatIconSet>('3TrafficLights1');
  const [iconReverse, setIconReverse] = useState(false);
  const [iconShowValue, setIconShowValue] = useState(true);
  const [error, setError] = useState<string | undefined>(undefined);

  const rules = sheet?.conditionalFormats ?? [];
  const needsOperator = kind === 'cellIs';
  const needsValue1 =
    kind === 'cellIs' ||
    kind === 'containsText' ||
    kind === 'notContainsText' ||
    kind === 'beginsWith' ||
    kind === 'endsWith' ||
    kind === 'top10';
  const needsValue2 = kind === 'cellIs' && (operator === 'between' || operator === 'notBetween');
  const isTextKind =
    kind === 'containsText' || kind === 'notContainsText' || kind === 'beginsWith' || kind === 'endsWith';

  const addRule = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      const scaleColors =
        scalePreset === 'gyr'
          ? ['63BE7B', 'FFEB84', 'F8696B']
          : scalePreset === 'wb'
            ? ['FFFFFF', '4472C4']
            : ['F8696B', 'FFEB84', '63BE7B'];
      const rule = createConditionalFormatRule(target, {
        sqref: sqref.trim(),
        kind,
        ...(needsOperator ? { operator } : {}),
        ...(kind === 'cellIs' ? { formula1: formula1.trim() } : {}),
        ...(needsValue2 ? { formula2: formula2.trim() } : {}),
        ...(isTextKind ? { text: formula1 } : {}),
        ...(kind === 'top10' ? { rank: Math.max(1, Number(formula1) || 10) } : {}),
        ...(kind === 'dataBar'
          ? { dataBarColor }
          : kind === 'colorScale'
            ? { colorScaleColors: scaleColors }
            : kind === 'iconSet'
              ? { iconSet, iconReverse, iconShowValue }
              : { style: { fillColor, fontColor: textColor, bold } }),
      });
      addConditionalFormat(target, rule);
      props.onCommit(next);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const removeRule = (id: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    removeConditionalFormat(target, id);
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-mfc-title"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-mfc-title">{props.copy.cfTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.cfRange}</span>
              <input value={sqref} onChange={(e) => setSqref(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field">
              <span>{props.copy.cfKind}</span>
              <select value={kind} onChange={(e) => setKind(e.target.value as ConditionalFormatRuleKind)}>
                {CF_KINDS.map((k) => (
                  <option key={k} value={k}>
                    {cfKindLabel(props.copy, k)}
                  </option>
                ))}
              </select>
            </label>
          </div>

          {needsOperator || needsValue1 ? (
            <div className="cf-dialog-grid">
              {needsOperator ? (
                <label className="cf-field">
                  <span>{props.copy.cfOperator}</span>
                  <select value={operator} onChange={(e) => setOperator(e.target.value as ConditionalFormatOperator)}>
                    {CF_OPERATORS.map((op) => (
                      <option key={op} value={op}>
                        {operatorLabel(props.copy, op)}
                      </option>
                    ))}
                  </select>
                </label>
              ) : null}
              {needsValue1 ? (
                <label className="cf-field">
                  <span>{props.copy.cfValue1}</span>
                  <input value={formula1} onChange={(e) => setFormula1(e.target.value)} spellCheck={false} />
                </label>
              ) : null}
              {needsValue2 ? (
                <label className="cf-field">
                  <span>{props.copy.cfValue2}</span>
                  <input value={formula2} onChange={(e) => setFormula2(e.target.value)} spellCheck={false} />
                </label>
              ) : null}
            </div>
          ) : null}

          {kind === 'dataBar' ? (
            <label className="cf-field">
              <span>{props.copy.cfDataBarColor}</span>
              <input type="color" value={dataBarColor} onChange={(e) => setDataBarColor(e.target.value)} />
            </label>
          ) : kind === 'colorScale' ? (
            <label className="cf-field">
              <span>{props.copy.cfColorScale}</span>
              <select value={scalePreset} onChange={(e) => setScalePreset(e.target.value as 'ryg' | 'gyr' | 'wb')}>
                <option value="ryg">{props.copy.cfScaleRedYellowGreen}</option>
                <option value="gyr">{props.copy.cfScaleGreenYellowRed}</option>
                <option value="wb">{props.copy.cfScaleWhiteBlue}</option>
              </select>
            </label>
          ) : kind === 'iconSet' ? (
            <div className="cf-dialog-grid">
              <label className="cf-field">
                <span>{props.copy.cfIconSetPreset}</span>
                <select value={iconSet} onChange={(e) => setIconSet(e.target.value as ConditionalFormatIconSet)}>
                  <option value="3TrafficLights1">{props.copy.cfIconSetTraffic}</option>
                  <option value="3Arrows">{props.copy.cfIconSetArrows3}</option>
                  <option value="3Flags">{props.copy.cfIconSetFlags3}</option>
                  <option value="3Stars">{props.copy.cfIconSetStars3}</option>
                  <option value="4Arrows">{props.copy.cfIconSetArrows4}</option>
                  <option value="5Rating">{props.copy.cfIconSetRating5}</option>
                </select>
              </label>
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={iconReverse} onChange={(e) => setIconReverse(e.target.checked)} />
                <span>{props.copy.cfIconReverse}</span>
              </label>
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={iconShowValue} onChange={(e) => setIconShowValue(e.target.checked)} />
                <span>{props.copy.cfIconShowValue}</span>
              </label>
            </div>
          ) : (
            <div className="cf-dialog-grid">
              <label className="cf-field">
                <span>{props.copy.cfFillColor}</span>
                <input type="color" value={fillColor} onChange={(e) => setFillColor(e.target.value)} />
              </label>
              <label className="cf-field">
                <span>{props.copy.cfTextColor}</span>
                <input type="color" value={textColor} onChange={(e) => setTextColor(e.target.value)} />
              </label>
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={bold} onChange={(e) => setBold(e.target.checked)} />
                <span>{props.copy.cfBold}</span>
              </label>
            </div>
          )}

          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}

          <div className="cf-dialog-item-actions">
            <button type="button" className="cf-button cf-button-primary" onClick={addRule}>
              {props.copy.cfAddRule}
            </button>
          </div>

          <section className="cf-dialog-section">
            <h3>{props.copy.cfExisting}</h3>
            {rules.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {rules.map((rule) => (
                  <div key={rule.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>
                        {rule.sqref} — {cfKindLabel(props.copy, rule.kind)}
                      </strong>
                      <span className="cf-dialog-item-meta">
                        {rule.operator !== undefined ? `${operatorLabel(props.copy, rule.operator)} ` : ''}
                        {rule.formula1 ?? rule.text ?? (rule.rank !== undefined ? String(rule.rank) : '')}
                      </span>
                    </div>
                    <button
                      type="button"
                      className="cf-button cf-button-sm"
                      onClick={() => removeRule(rule.id)}
                    >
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

// ---------------------------------------------------------------------------
// 3. Data Validation Dialog
// ---------------------------------------------------------------------------

/** Props of {@link DataValidationDialog}. */
export interface DataValidationDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

export function DataValidationDialog(props: DataValidationDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const [sqref, setSqref] = useState(props.initialRange || 'A2:A20');
  const [type, setType] = useState<DataValidationType>('list');
  const [operator, setOperator] = useState<DataValidationOperator>('between');
  const [formula1, setFormula1] = useState('"Oui,Non"');
  const [formula2, setFormula2] = useState('');
  const [allowBlank, setAllowBlank] = useState(true);
  const [showDropDown, setShowDropDown] = useState(true);
  const [promptTitle, setPromptTitle] = useState('');
  const [prompt, setPrompt] = useState('');
  const [errorTitle, setErrorTitle] = useState('');
  const [errorMsg, setErrorMsg] = useState('');
  const [error, setError] = useState<string | undefined>(undefined);

  const rules = sheet?.dataValidations ?? [];
  const needsOperator = type === 'whole' || type === 'decimal' || type === 'date' || type === 'textLength';
  const needsFormula2 = needsOperator && (operator === 'between' || operator === 'notBetween');

  const addRule = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (target === undefined) return;
      const rule = createDataValidation({
        sqref: sqref.trim(),
        type,
        ...(needsOperator ? { operator } : {}),
        formula1: formula1.trim(),
        ...(needsFormula2 && formula2.trim() !== '' ? { formula2: formula2.trim() } : {}),
        allowBlank,
        showDropDown,
        ...(promptTitle.trim() === '' ? {} : { promptTitle: promptTitle.trim() }),
        ...(prompt.trim() === '' ? {} : { prompt: prompt.trim() }),
        ...(errorTitle.trim() === '' ? {} : { errorTitle: errorTitle.trim() }),
        ...(errorMsg.trim() === '' ? {} : { error: errorMsg.trim() }),
      });
      addDataValidation(target, rule);
      props.onCommit(next);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const removeRule = (id: string): void => {
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    removeDataValidation(target, id);
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-dv-title"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-dv-title">{props.copy.dvTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.dvRange}</span>
              <input value={sqref} onChange={(e) => setSqref(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field">
              <span>{props.copy.dvType}</span>
              <select value={type} onChange={(e) => setType(e.target.value as DataValidationType)}>
                {DV_TYPES.map((t) => (
                  <option key={t} value={t}>
                    {dvTypeLabel(props.copy, t)}
                  </option>
                ))}
              </select>
            </label>
          </div>

          <div className="cf-dialog-grid">
            {needsOperator ? (
              <label className="cf-field">
                <span>{props.copy.dvOperator}</span>
                <select value={operator} onChange={(e) => setOperator(e.target.value as DataValidationOperator)}>
                  {DV_OPERATORS.map((op) => (
                    <option key={op} value={op}>
                      {operatorLabel(props.copy, op)}
                    </option>
                  ))}
                </select>
              </label>
            ) : null}
            <label className="cf-field">
              <span>{props.copy.dvFormula1}</span>
              <input value={formula1} onChange={(e) => setFormula1(e.target.value)} spellCheck={false} />
            </label>
            {needsFormula2 ? (
              <label className="cf-field">
                <span>{props.copy.dvFormula2}</span>
                <input value={formula2} onChange={(e) => setFormula2(e.target.value)} spellCheck={false} />
              </label>
            ) : null}
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field cf-field-inline">
              <input type="checkbox" checked={allowBlank} onChange={(e) => setAllowBlank(e.target.checked)} />
              <span>{props.copy.dvAllowBlank}</span>
            </label>
            {type === 'list' ? (
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={showDropDown} onChange={(e) => setShowDropDown(e.target.checked)} />
                <span>{props.copy.dvShowDropDown}</span>
              </label>
            ) : null}
          </div>

          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.dvPromptTitle}</span>
              <input value={promptTitle} onChange={(e) => setPromptTitle(e.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.dvPrompt}</span>
              <input value={prompt} onChange={(e) => setPrompt(e.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.dvErrorTitle}</span>
              <input value={errorTitle} onChange={(e) => setErrorTitle(e.target.value)} />
            </label>
            <label className="cf-field">
              <span>{props.copy.dvError}</span>
              <input value={errorMsg} onChange={(e) => setErrorMsg(e.target.value)} />
            </label>
          </div>

          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}

          <div className="cf-dialog-item-actions">
            <button type="button" className="cf-button cf-button-primary" onClick={addRule}>
              {props.copy.dvAddRule}
            </button>
          </div>

          <section className="cf-dialog-section">
            <h3>{props.copy.dvExisting}</h3>
            {rules.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {rules.map((rule) => (
                  <div key={rule.id} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>
                        {rule.sqref} — {dvTypeLabel(props.copy, rule.type)}
                      </strong>
                      <span className="cf-dialog-item-meta">
                        {rule.formula1}
                        {rule.formula2 !== undefined ? ` .. ${rule.formula2}` : ''}
                      </span>
                    </div>
                    <button type="button" className="cf-button cf-button-sm" onClick={() => removeRule(rule.id)}>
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

// ---------------------------------------------------------------------------
// 4. Defined Names Manager Dialog
// ---------------------------------------------------------------------------

/** Props of {@link NameManagerDialog}. */
export interface NameManagerDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialRange: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

export function NameManagerDialog(props: NameManagerDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const activeSheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const defaultRef =
    activeSheet === undefined
      ? '=A1'
      : `='${activeSheet.name.replace(/'/g, "''")}'!${props.initialRange || 'A1'}`;
  const [name, setName] = useState('');
  const [refersTo, setRefersTo] = useState(defaultRef);
  const [scope, setScope] = useState<string>('');
  const [error, setError] = useState<string | undefined>(undefined);

  const names = listDefinedNames(props.workbook);

  const saveName = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      upsertDefinedName(next, {
        name: name.trim(),
        refersTo: refersTo.trim(),
        ...(scope === '' ? {} : { sheetId: scope }),
      });
      setName('');
      props.onCommit(next);
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const remove = (entryName: string, sheetId?: string): void => {
    const next = cloneWorkbook(props.workbook);
    deleteDefinedName(next, entryName, sheetId);
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-names-title"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-names-title">{props.copy.nameManagerTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.nameManagerName}</span>
              <input value={name} onChange={(e) => setName(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field">
              <span>{props.copy.nameManagerScope}</span>
              <select value={scope} onChange={(e) => setScope(e.target.value)}>
                <option value="">{props.copy.nameManagerScopeWorkbook}</option>
                {props.workbook.sheets.map((s) => (
                  <option key={s.id} value={s.id}>
                    {s.name}
                  </option>
                ))}
              </select>
            </label>
          </div>
          <label className="cf-field">
            <span>{props.copy.nameManagerRefersTo}</span>
            <input value={refersTo} onChange={(e) => setRefersTo(e.target.value)} spellCheck={false} />
          </label>
          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
          <div className="cf-dialog-item-actions">
            <button type="button" className="cf-button cf-button-primary" onClick={saveName}>
              {props.copy.nameManagerSave}
            </button>
          </div>

          <section className="cf-dialog-section">
            <h3>{props.copy.nameManagerExisting}</h3>
            {names.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {names.map((entry) => {
                  const scopeLabel =
                    entry.sheetId === undefined
                      ? props.copy.nameManagerScopeWorkbook
                      : (props.workbook.sheets.find((s) => s.id === entry.sheetId)?.name ?? entry.sheetId);
                  return (
                    <div key={`${entry.name}:${entry.sheetId ?? 'wb'}`} className="cf-dialog-item">
                      <div className="cf-dialog-item-info">
                        <strong>{entry.name}</strong>
                        <span className="cf-dialog-item-meta">
                          {entry.refersTo} · {scopeLabel}
                        </span>
                      </div>
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        onClick={() => remove(entry.name, entry.sheetId)}
                      >
                        {props.copy.dialogRemove}
                      </button>
                    </div>
                  );
                })}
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

// ---------------------------------------------------------------------------
// 5. Hyperlink Dialog
// ---------------------------------------------------------------------------

/** Props of {@link HyperlinkDialog}. */
export interface HyperlinkDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialCell: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
  onOpenHyperlink(target: string): void;
}

export function HyperlinkDialog(props: HyperlinkDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const initialKey = (props.initialCell || 'A1').toUpperCase();
  const existingCell = sheet?.cells.get(initialKey);

  const [cellRef, setCellRef] = useState(initialKey);
  const [target, setTarget] = useState(existingCell?.l?.target ?? 'https://');
  const [label, setLabel] = useState(existingCell === undefined ? '' : cellDisplayText(existingCell));
  const [tooltip, setTooltip] = useState(existingCell?.l?.tooltip ?? '');
  const [error, setError] = useState<string | undefined>(undefined);

  const links = sheet === undefined ? [] : listSheetHyperlinks(sheet);

  const saveLink = (): void => {
    setError(undefined);
    try {
      const next = cloneWorkbook(props.workbook);
      const targetSheet = next.sheets[props.sheetIndex] ?? next.sheets[0];
      if (targetSheet === undefined) return;
      setCellHyperlink(
        targetSheet,
        cellRef.trim().toUpperCase(),
        {
          target: target.trim(),
          ...(tooltip.trim() === '' ? {} : { tooltip: tooltip.trim() }),
        },
        label.trim() === '' ? undefined : label,
      );
      props.onCommit(next);
      props.onClose();
    } catch (caught) {
      setError(caught instanceof Error ? caught.message : String(caught));
    }
  };

  const removeLink = (key: string): void => {
    const next = cloneWorkbook(props.workbook);
    const targetSheet = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (targetSheet === undefined) return;
    removeCellHyperlink(targetSheet, key);
    props.onCommit(next);
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-link-title"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-link-title">{props.copy.hyperlinkTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.hyperlinkCell}</span>
              <input value={cellRef} onChange={(e) => setCellRef(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field">
              <span>{props.copy.hyperlinkLabel}</span>
              <input value={label} onChange={(e) => setLabel(e.target.value)} />
            </label>
          </div>
          <label className="cf-field">
            <span>{props.copy.hyperlinkTarget}</span>
            <input value={target} onChange={(e) => setTarget(e.target.value)} spellCheck={false} />
          </label>
          <label className="cf-field">
            <span>{props.copy.hyperlinkTooltip}</span>
            <input value={tooltip} onChange={(e) => setTooltip(e.target.value)} />
          </label>
          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
          <div className="cf-dialog-item-actions">
            <button type="button" className="cf-button cf-button-primary" onClick={saveLink}>
              {props.copy.hyperlinkSave}
            </button>
            {existingCell?.l !== undefined ? (
              <button
                type="button"
                className="cf-button"
                onClick={() => {
                  removeLink(cellRef.trim().toUpperCase());
                  props.onClose();
                }}
              >
                {props.copy.hyperlinkRemove}
              </button>
            ) : null}
          </div>

          <section className="cf-dialog-section">
            <h3>{props.copy.hyperlinkExisting}</h3>
            {links.length === 0 ? (
              <p className="cf-dialog-note">{props.copy.dialogEmptyList}</p>
            ) : (
              <div className="cf-dialog-list">
                {links.map((entry) => (
                  <div key={entry.ref} className="cf-dialog-item">
                    <div className="cf-dialog-item-info">
                      <strong>{entry.ref}</strong>
                      <span className="cf-dialog-item-meta">{entry.link.target}</span>
                    </div>
                    <div className="cf-dialog-item-actions">
                      <button
                        type="button"
                        className="cf-button cf-button-sm"
                        onClick={() => props.onOpenHyperlink(entry.link.target)}
                      >
                        {props.copy.hyperlinkOpen}
                      </button>
                      <button type="button" className="cf-button cf-button-sm" onClick={() => removeLink(entry.ref)}>
                        {props.copy.dialogRemove}
                      </button>
                    </div>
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

// ---------------------------------------------------------------------------
// 6. Paste Special Dialog
// ---------------------------------------------------------------------------

/** Props of {@link PasteSpecialDialog}. */
export interface PasteSpecialDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialSource: string;
  initialTarget: string;
  onClose(): void;
  onCommit(next: WorkbookModel): void;
}

export function PasteSpecialDialog(props: PasteSpecialDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const [sourceText, setSourceText] = useState(props.initialSource || 'A1:B5');
  const [targetText, setTargetText] = useState(props.initialTarget || 'D1');
  const [mode, setMode] = useState<PasteSpecialMode>('values');
  const [error, setError] = useState<string | undefined>(undefined);

  const applyPaste = (): void => {
    setError(undefined);
    const sourceRange = parseRangeOrCell(sourceText);
    const destRange = parseRangeOrCell(targetText);
    if (sourceRange === undefined || destRange === undefined) {
      setError(`${sourceText} -> ${targetText}`);
      return;
    }
    const next = cloneWorkbook(props.workbook);
    const sheet = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (sheet === undefined) return;
    pasteSpecialRange(next, sheet, sourceRange, sheet, toCellKey(destRange.start), mode);
    props.onCommit(next);
    props.onClose();
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-paste-special-title"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-paste-special-title">{props.copy.pasteSpecialTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-grid">
            <label className="cf-field">
              <span>{props.copy.pasteSpecialSource}</span>
              <input value={sourceText} onChange={(e) => setSourceText(e.target.value)} spellCheck={false} />
            </label>
            <label className="cf-field">
              <span>{props.copy.pasteSpecialTarget}</span>
              <input value={targetText} onChange={(e) => setTargetText(e.target.value)} spellCheck={false} />
            </label>
          </div>
          <label className="cf-field">
            <span>{props.copy.pasteSpecialMode}</span>
            <select value={mode} onChange={(e) => setMode(e.target.value as PasteSpecialMode)}>
              <option value="values">{props.copy.pasteSpecialValues}</option>
              <option value="formulas">{props.copy.pasteSpecialFormulas}</option>
              <option value="formats">{props.copy.pasteSpecialFormats}</option>
              <option value="valuesAndFormats">{props.copy.pasteSpecialValuesAndFormats}</option>
              <option value="transpose">{props.copy.pasteSpecialTranspose}</option>
              <option value="add">{props.copy.pasteSpecialAdd}</option>
              <option value="subtract">{props.copy.pasteSpecialSubtract}</option>
              <option value="multiply">{props.copy.pasteSpecialMultiply}</option>
              <option value="divide">{props.copy.pasteSpecialDivide}</option>
            </select>
          </label>
          {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
        </div>
        <div className="cf-dialog-footer">
          <button type="button" className="cf-button" onClick={props.onClose}>
            {props.copy.dialogClose}
          </button>
          <button type="button" className="cf-button cf-button-primary" onClick={applyPaste}>
            {props.copy.pasteSpecialApply}
          </button>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------------
// 7. Data Tools Dialog (Remove Duplicates + Text to Columns)
// ---------------------------------------------------------------------------

/** Props of {@link DataToolsDialog}. */
export interface DataToolsDialogProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheetIndex: number;
  initialRange: string;
  initialTab: 'duplicates' | 'textToCols';
  onClose(): void;
  onCommit(next: WorkbookModel, detail?: { removedDuplicates?: number; splitRows?: number; maxColumns?: number }): void;
}

export function DataToolsDialog(props: DataToolsDialogProps): ReactElement {
  useEscapeClose(props.onClose);
  const sheet = props.workbook.sheets[props.sheetIndex] ?? props.workbook.sheets[0];
  const fallbackRange = useMemo(() => {
    if (props.initialRange.includes(':')) return props.initialRange;
    const used = sheet === undefined ? undefined : getUsedRange(sheet);
    return used === undefined ? 'A1:C10' : formatRangeA1(used);
  }, [props.initialRange, sheet]);

  const [tab, setTab] = useState<'duplicates' | 'textToCols'>(props.initialTab);
  const [dupRange, setDupRange] = useState(fallbackRange);
  const [dupHeader, setDupHeader] = useState(true);
  const [dupCols, setDupCols] = useState('');

  const [ttcRange, setTtcRange] = useState(props.initialRange || 'A1:A10');
  const [delimChoice, setDelimChoice] = useState<'comma' | 'semicolon' | 'tab' | 'space' | 'custom'>('comma');
  const [customDelim, setCustomDelim] = useState('|');
  const [consecutive, setConsecutive] = useState(false);
  const [parseTypes, setParseTypes] = useState(true);
  const [error, setError] = useState<string | undefined>(undefined);

  const effectiveDelimiter =
    delimChoice === 'comma'
      ? ','
      : delimChoice === 'semicolon'
        ? ';'
        : delimChoice === 'tab'
          ? '\t'
          : delimChoice === 'space'
            ? ' '
            : customDelim || ',';

  const previewRows = useMemo(() => {
    if (sheet === undefined) return [];
    const parsed = parseRangeOrCell(ttcRange);
    if (parsed === undefined) return [];
    const rows: string[][] = [];
    const limit = Math.min(parsed.end.row, parsed.start.row + 4);
    for (let r = parsed.start.row; r <= limit; r += 1) {
      const cell = sheet.cells.get(toCellKey({ row: r, col: parsed.start.col }));
      const text = cell === undefined ? '' : cellDisplayText(cell);
      if (text === '') continue;
      const parts = consecutive
        ? text.split(effectiveDelimiter).filter((p) => p !== '')
        : text.split(effectiveDelimiter);
      rows.push(parts.map((p) => p.trim()));
    }
    return rows;
  }, [sheet, ttcRange, effectiveDelimiter, consecutive]);

  const runDuplicates = (): void => {
    setError(undefined);
    const parsed = parseRangeOrCell(dupRange);
    if (parsed === undefined) {
      setError(dupRange);
      return;
    }
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    const columns =
      dupCols.trim() === ''
        ? undefined
        : dupCols
            .split(/[,\s;]+/)
            .map((tok) => Number(tok) - 1)
            .filter((idx) => Number.isInteger(idx) && idx >= 0)
            .map((offset) => parsed.start.col + offset);
    const result = removeDuplicateRows(target, parsed, {
      hasHeader: dupHeader,
      ...(columns !== undefined && columns.length > 0 ? { columns } : {}),
    });
    props.onCommit(next, { removedDuplicates: result.removedCount });
    props.onClose();
  };

  const runTextToCols = (): void => {
    setError(undefined);
    const parsed = parseRangeOrCell(ttcRange);
    if (parsed === undefined) {
      setError(ttcRange);
      return;
    }
    const next = cloneWorkbook(props.workbook);
    const target = next.sheets[props.sheetIndex] ?? next.sheets[0];
    if (target === undefined) return;
    const result = textToColumns(target, parsed, {
      delimiter: effectiveDelimiter,
      treatConsecutiveAsOne: consecutive,
      parseTypes,
    });
    props.onCommit(next, { splitRows: result.splitRows, maxColumns: result.maxColumns });
    props.onClose();
  };

  return (
    <div className="cf-dialog-backdrop" role="presentation" onClick={props.onClose}>
      <div
        className="cf-dialog cf-dialog-wide"
        role="dialog"
        aria-modal="true"
        aria-labelledby="cf-datatools-title"
        onClick={(event) => event.stopPropagation()}
      >
        <div className="cf-dialog-header">
          <h2 id="cf-datatools-title">{props.copy.dataToolsTitle}</h2>
          <button type="button" className="cf-strip-close" onClick={props.onClose} aria-label={props.copy.dialogClose}>
            ×
          </button>
        </div>
        <div className="cf-dialog-body">
          <div className="cf-dialog-tabs">
            <button
              type="button"
              className={`cf-button cf-button-sm${tab === 'duplicates' ? ' cf-button-primary' : ''}`}
              onClick={() => setTab('duplicates')}
            >
              {props.copy.dataToolsTabDuplicates}
            </button>
            <button
              type="button"
              className={`cf-button cf-button-sm${tab === 'textToCols' ? ' cf-button-primary' : ''}`}
              onClick={() => setTab('textToCols')}
            >
              {props.copy.dataToolsTabTextToCols}
            </button>
          </div>

          {tab === 'duplicates' ? (
            <>
              <label className="cf-field">
                <span>{props.copy.duplicatesRange}</span>
                <input value={dupRange} onChange={(e) => setDupRange(e.target.value)} spellCheck={false} />
              </label>
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={dupHeader} onChange={(e) => setDupHeader(e.target.checked)} />
                <span>{props.copy.duplicatesHasHeader}</span>
              </label>
              <label className="cf-field">
                <span>{props.copy.duplicatesColumnsHint}</span>
                <input value={dupCols} onChange={(e) => setDupCols(e.target.value)} spellCheck={false} />
              </label>
              {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
              <div className="cf-dialog-item-actions">
                <button type="button" className="cf-button cf-button-primary" onClick={runDuplicates}>
                  {props.copy.duplicatesRun}
                </button>
              </div>
            </>
          ) : (
            <>
              <div className="cf-dialog-grid">
                <label className="cf-field">
                  <span>{props.copy.textToColsRange}</span>
                  <input value={ttcRange} onChange={(e) => setTtcRange(e.target.value)} spellCheck={false} />
                </label>
                <label className="cf-field">
                  <span>{props.copy.textToColsDelimiter}</span>
                  <select
                    value={delimChoice}
                    onChange={(e) => setDelimChoice(e.target.value as typeof delimChoice)}
                  >
                    <option value="comma">{props.copy.textToColsDelimComma}</option>
                    <option value="semicolon">{props.copy.textToColsDelimSemicolon}</option>
                    <option value="tab">{props.copy.textToColsDelimTab}</option>
                    <option value="space">{props.copy.textToColsDelimSpace}</option>
                    <option value="custom">{props.copy.textToColsDelimCustom}</option>
                  </select>
                </label>
              </div>
              {delimChoice === 'custom' ? (
                <label className="cf-field">
                  <span>{props.copy.textToColsDelimCustom}</span>
                  <input value={customDelim} onChange={(e) => setCustomDelim(e.target.value)} maxLength={4} />
                </label>
              ) : null}
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={consecutive} onChange={(e) => setConsecutive(e.target.checked)} />
                <span>{props.copy.textToColsConsecutive}</span>
              </label>
              <label className="cf-field cf-field-inline">
                <input type="checkbox" checked={parseTypes} onChange={(e) => setParseTypes(e.target.checked)} />
                <span>{props.copy.textToColsParseTypes}</span>
              </label>
              {previewRows.length > 0 ? (
                <section className="cf-dialog-section">
                  <h3>{props.copy.textToColsPreview}</h3>
                  <table className="cf-preview-table">
                    <tbody>
                      {previewRows.map((cells, rIdx) => (
                        <tr key={rIdx}>
                          {cells.map((cell, cIdx) => (
                            <td key={cIdx}>{cell}</td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </section>
              ) : null}
              {error === undefined ? null : <p className="cf-dialog-error">{error}</p>}
              <div className="cf-dialog-item-actions">
                <button type="button" className="cf-button cf-button-primary" onClick={runTextToCols}>
                  {props.copy.textToColsRun}
                </button>
              </div>
            </>
          )}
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
