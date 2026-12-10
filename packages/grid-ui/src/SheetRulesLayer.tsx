/**
 * Interactive worksheet rules overlay on top of the grid:
 * - Evaluated conditional formatting fills, color scales, and data bars
 * - Interactive AutoFilter header buttons and value filter popover
 * - Active-cell Data Validation dropdown picker and input prompt
 * - Active-cell Hyperlink quick launcher chip
 */

import {
  applySheetFilter,
  clearSheetFilter,
  cloneWorkbook,
  columnIndexToName,
  evaluateConditionalFormats,
  getDistinctColumnValues,
  normalizeRange,
  parseCellKey,
  resolveValidationList,
  sortSheetRange,
  validationForCell,
  type ConditionalFormatIconSet,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';
import { useEffect, useMemo, useState, type ReactElement } from 'react';

import { COLUMN_HEADER_HEIGHT, ROW_HEADER_WIDTH, columnOffset, rowOffset } from './chart-layout.js';
import type { GridCopy } from './i18n.js';
import { charactersToPixels, pointsToPixels } from './sizes.js';

const MAX_CF_OVERLAY_CELLS = 2500;

/** Props of {@link SheetRulesLayer}. */
export interface SheetRulesLayerProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheet: SheetModel;
  activeCell?: string;
  onCommitWorkbook(next: WorkbookModel): void;
  onSelectValidationValue(cellKey: string, value: string): void;
  onOpenHyperlink(target: string): void;
}

interface CellRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

function cellRect(sheet: SheetModel, row: number, col: number): CellRect | undefined {
  if (sheet.hiddenRows.has(row) || sheet.hiddenCols.has(col)) return undefined;
  const left = ROW_HEADER_WIDTH + columnOffset(sheet, col);
  const top = COLUMN_HEADER_HEIGHT + rowOffset(sheet, row);
  const width = charactersToPixels(sheet.colWidths.get(col) ?? sheet.defaultColWidth);
  const height = pointsToPixels(sheet.rowHeights.get(row) ?? sheet.defaultRowHeight);
  return { left, top, width, height };
}

function IconSetBadge(props: { iconSet: ConditionalFormatIconSet; index: number }): ReactElement {
  const { iconSet, index } = props;
  const red = '#D14343';
  const amber = '#EAB308';
  const green = '#1F9D55';
  const muted = '#CBD5E1';

  if (iconSet === '3TrafficLights1') {
    const fill = index === 0 ? red : index === 1 ? amber : green;
    return (
      <svg className="cf-cf-icon" width={12} height={12} viewBox="0 0 12 12" aria-hidden="true">
        <circle cx={6} cy={6} r={4.5} fill={fill} />
      </svg>
    );
  }
  if (iconSet === '3Arrows' || iconSet === '4Arrows') {
    const isHigh = iconSet === '4Arrows' ? index >= 2 : index === 2;
    const isLow = index === 0;
    const fill = isLow ? red : isHigh ? green : amber;
    const points = isLow ? '6,10.5 1.5,2.5 10.5,2.5' : isHigh ? '6,1.5 1.5,9.5 10.5,9.5' : '10.5,6 2.5,2 2.5,10';
    return (
      <svg className="cf-cf-icon" width={12} height={12} viewBox="0 0 12 12" aria-hidden="true">
        <polygon points={points} fill={fill} />
      </svg>
    );
  }
  if (iconSet === '3Flags') {
    const fill = index === 0 ? red : index === 1 ? amber : green;
    return (
      <svg className="cf-cf-icon" width={12} height={12} viewBox="0 0 12 12" aria-hidden="true">
        <line x1={2.5} y1={1.5} x2={2.5} y2={10.5} stroke="#475569" strokeWidth={1.2} />
        <polygon points="2.5,1.5 10.5,4.2 2.5,7" fill={fill} />
      </svg>
    );
  }
  if (iconSet === '3Stars') {
    const fill = index === 0 ? muted : amber;
    return (
      <svg className="cf-cf-icon" width={12} height={12} viewBox="0 0 12 12" aria-hidden="true">
        <polygon points="6,1 7.4,4.3 11,4.6 8.2,6.9 9.1,10.5 6,8.6 2.9,10.5 3.8,6.9 1,4.6 4.6,4.3" fill={fill} />
      </svg>
    );
  }
  return (
    <svg className="cf-cf-icon" width={14} height={12} viewBox="0 0 14 12" aria-hidden="true">
      {[0, 1, 2, 3].map((b) => (
        <rect
          key={b}
          x={b * 3.5}
          y={10 - (b + 1) * 2.2}
          width={2.5}
          height={(b + 1) * 2.2}
          fill={b < index ? green : muted}
          rx={0.5}
        />
      ))}
    </svg>
  );
}

/**
 * Renders live conditional formatting visuals, AutoFilter popovers, validation dropdowns,
 * and active-cell hyperlink launchers above the Univer canvas.
 */
export function SheetRulesLayer(props: SheetRulesLayerProps): ReactElement | null {
  const { sheet, workbook, activeCell, copy } = props;
  const [openFilterCol, setOpenFilterCol] = useState<number | undefined>(undefined);
  const [selectedValues, setSelectedValues] = useState<Set<string>>(new Set());
  const [dvMenuOpen, setDvMenuOpen] = useState(false);

  useEffect(() => {
    setDvMenuOpen(false);
  }, [activeCell, sheet.id]);

  useEffect(() => {
    setOpenFilterCol(undefined);
  }, [sheet.id]);

  const cfEntries = useMemo(() => {
    if ((sheet.conditionalFormats?.length ?? 0) === 0) return [];
    const evaluated = evaluateConditionalFormats(sheet);
    const items: {
      key: string;
      rect: CellRect;
      fill?: string;
      barColor?: string;
      barRatio?: number;
      textColor?: string;
      bold?: boolean;
      iconSet?: ConditionalFormatIconSet;
      iconIndex?: number;
    }[] = [];
    for (const [key, fmt] of evaluated) {
      if (items.length >= MAX_CF_OVERLAY_CELLS) break;
      const ref = parseCellKey(key);
      if (ref === undefined) continue;
      const rect = cellRect(sheet, ref.row, ref.col);
      if (rect === undefined) continue;
      items.push({
        key,
        rect,
        ...(fmt.fillColor === undefined ? {} : { fill: fmt.fillColor }),
        ...(fmt.dataBarColor === undefined ? {} : { barColor: fmt.dataBarColor }),
        ...(fmt.dataBarRatio === undefined ? {} : { barRatio: fmt.dataBarRatio }),
        ...(fmt.fontColor === undefined ? {} : { textColor: fmt.fontColor }),
        ...(fmt.bold === true ? { bold: true } : {}),
        ...(fmt.iconSet === undefined ? {} : { iconSet: fmt.iconSet }),
        ...(fmt.iconIndex === undefined ? {} : { iconIndex: fmt.iconIndex }),
      });
    }
    return items;
  }, [sheet]);

  const filterRange = useMemo(() => {
    if (sheet.autoFilter === undefined) return undefined;
    return normalizeRange(sheet.autoFilter);
  }, [sheet.autoFilter]);

  const filterHeaders = useMemo(() => {
    if (filterRange === undefined) return [];
    const cols: { col: number; rect: CellRect }[] = [];
    for (let col = filterRange.start.col; col <= filterRange.end.col; col += 1) {
      const rect = cellRect(sheet, filterRange.start.row, col);
      if (rect !== undefined) cols.push({ col, rect });
    }
    return cols;
  }, [filterRange, sheet]);

  const distinctForOpenCol = useMemo(() => {
    if (filterRange === undefined || openFilterCol === undefined) return [];
    return getDistinctColumnValues(sheet, filterRange, openFilterCol);
  }, [filterRange, openFilterCol, sheet]);

  const activeRef = useMemo(() => {
    if (activeCell === undefined || activeCell === '') return undefined;
    const first = activeCell.split(':')[0]?.replace(/\$/g, '') ?? '';
    return parseCellKey(first);
  }, [activeCell]);

  const activeKey = useMemo(() => {
    if (activeCell === undefined || activeCell === '') return undefined;
    return activeCell.split(':')[0]?.replace(/\$/g, '').toUpperCase();
  }, [activeCell]);

  const activeRect = useMemo(() => {
    if (activeRef === undefined) return undefined;
    return cellRect(sheet, activeRef.row, activeRef.col);
  }, [activeRef, sheet]);

  const activeValidation = useMemo(() => {
    if (activeKey === undefined) return undefined;
    return validationForCell(sheet, activeKey);
  }, [activeKey, sheet]);

  const validationOptions = useMemo(() => {
    if (activeValidation === undefined || activeValidation.type !== 'list') return [];
    if (activeValidation.showDropDown === false) return [];
    return resolveValidationList(workbook, sheet, activeValidation);
  }, [activeValidation, sheet, workbook]);

  const activeLink = activeKey === undefined ? undefined : sheet.cells.get(activeKey)?.l;

  const hasAnything =
    cfEntries.length > 0 ||
    filterHeaders.length > 0 ||
    validationOptions.length > 0 ||
    (activeValidation !== undefined && (activeValidation.prompt !== undefined || activeValidation.promptTitle !== undefined)) ||
    activeLink !== undefined;

  if (!hasAnything) return null;

  const openFilterPopover = (col: number): void => {
    if (openFilterCol === col) {
      setOpenFilterCol(undefined);
      return;
    }
    if (filterRange === undefined) return;
    const values = getDistinctColumnValues(sheet, filterRange, col);
    setSelectedValues(new Set(values));
    setOpenFilterCol(col);
  };

  const applyQuickSort = (col: number, direction: 'asc' | 'desc'): void => {
    if (filterRange === undefined) return;
    const next = cloneWorkbook(workbook);
    const target = next.sheets.find((entry) => entry.id === sheet.id);
    if (target === undefined) return;
    sortSheetRange(target, filterRange, { keys: [{ column: col, direction }], hasHeader: true });
    props.onCommitWorkbook(next);
    setOpenFilterCol(undefined);
  };

  const applyQuickFilter = (): void => {
    if (filterRange === undefined || openFilterCol === undefined) return;
    const next = cloneWorkbook(workbook);
    const target = next.sheets.find((entry) => entry.id === sheet.id);
    if (target === undefined) return;
    applySheetFilter(target, filterRange, [
      { column: openFilterCol, predicate: { kind: 'values', allowed: [...selectedValues] } },
    ]);
    props.onCommitWorkbook(next);
    setOpenFilterCol(undefined);
  };

  const clearQuickFilter = (): void => {
    const next = cloneWorkbook(workbook);
    const target = next.sheets.find((entry) => entry.id === sheet.id);
    if (target === undefined) return;
    clearSheetFilter(target, false);
    props.onCommitWorkbook(next);
    setOpenFilterCol(undefined);
  };

  return (
    <div className="cf-rules-layer">
      {cfEntries.map((item) => (
        <div
          key={`cf-${item.key}`}
          className="cf-rule-cell"
          style={{
            left: item.rect.left,
            top: item.rect.top,
            width: item.rect.width,
            height: item.rect.height,
            ...(item.fill === undefined ? {} : { backgroundColor: `#${item.fill}55` }),
            ...(item.textColor === undefined ? {} : { boxShadow: `inset 2px 0 0 #${item.textColor}` }),
            ...(item.bold === true ? { borderBottom: '2px solid rgba(11, 110, 79, 0.55)' } : {}),
          }}
        >
          {item.barRatio !== undefined && item.barRatio > 0 ? (
            <span
              className="cf-rule-databar"
              style={{
                width: `${Math.round(item.barRatio * 100)}%`,
                backgroundColor: `#${item.barColor ?? '638EC6'}66`,
                borderRight: `2px solid #${item.barColor ?? '638EC6'}`,
              }}
            />
          ) : null}
          {item.iconSet !== undefined && item.iconIndex !== undefined ? (
            <IconSetBadge iconSet={item.iconSet} index={item.iconIndex} />
          ) : null}
        </div>
      ))}

      {filterHeaders.map(({ col, rect }) => {
        const isOpen = openFilterCol === col;
        const isFiltered = sheet.hiddenRows.size > 0;
        return (
          <div
            key={`af-${col}`}
            className="cf-filter-anchor"
            style={{ left: rect.left + Math.max(0, rect.width - 18), top: rect.top + 1 }}
          >
            <button
              type="button"
              className={`cf-filter-btn${isFiltered ? ' cf-filter-btn-active' : ''}`}
              aria-label={`${copy.filterColumnLabel} ${columnIndexToName(col)}`}
              onClick={(event) => {
                event.stopPropagation();
                openFilterPopover(col);
              }}
            >
              ▾
            </button>
            {isOpen ? (
              <div
                className="cf-filter-popover"
                onMouseDown={(event) => event.stopPropagation()}
                onClick={(event) => event.stopPropagation()}
              >
                <div className="cf-filter-popover-actions">
                  <button type="button" className="cf-button cf-button-sm" onClick={() => applyQuickSort(col, 'asc')}>
                    A → Z
                  </button>
                  <button type="button" className="cf-button cf-button-sm" onClick={() => applyQuickSort(col, 'desc')}>
                    Z → A
                  </button>
                </div>
                <label className="cf-filter-check">
                  <input
                    type="checkbox"
                    checked={selectedValues.size === distinctForOpenCol.length}
                    onChange={(event) => {
                      if (event.target.checked) setSelectedValues(new Set(distinctForOpenCol));
                      else setSelectedValues(new Set());
                    }}
                  />
                  <span>{copy.filterSelectAll}</span>
                </label>
                <div className="cf-filter-values">
                  {distinctForOpenCol.map((val) => (
                    <label key={val === '' ? '__blank__' : val} className="cf-filter-check">
                      <input
                        type="checkbox"
                        checked={selectedValues.has(val)}
                        onChange={(event) => {
                          const next = new Set(selectedValues);
                          if (event.target.checked) next.add(val);
                          else next.delete(val);
                          setSelectedValues(next);
                        }}
                      />
                      <span>{val === '' ? copy.filterBlankValue : val}</span>
                    </label>
                  ))}
                </div>
                <div className="cf-filter-popover-footer">
                  <button type="button" className="cf-button cf-button-sm" onClick={clearQuickFilter}>
                    {copy.filterClear}
                  </button>
                  <button type="button" className="cf-button cf-button-sm cf-button-primary" onClick={applyQuickFilter}>
                    {copy.filterApply}
                  </button>
                </div>
              </div>
            ) : null}
          </div>
        );
      })}

      {activeRect !== undefined && activeKey !== undefined && validationOptions.length > 0 ? (
        <div
          className="cf-dv-anchor"
          style={{ left: activeRect.left + activeRect.width + 2, top: activeRect.top }}
        >
          <button
            type="button"
            className="cf-dv-trigger"
            aria-label={copy.dvDropdownAria}
            onClick={(event) => {
              event.stopPropagation();
              setDvMenuOpen((open) => !open);
            }}
          >
            ▾
          </button>
          {dvMenuOpen ? (
            <div className="cf-dv-menu" role="listbox" onMouseDown={(event) => event.stopPropagation()}>
              {validationOptions.map((option) => (
                <button
                  key={option}
                  type="button"
                  role="option"
                  className="cf-dv-option"
                  onClick={() => {
                    props.onSelectValidationValue(activeKey, option);
                    setDvMenuOpen(false);
                  }}
                >
                  {option}
                </button>
              ))}
            </div>
          ) : null}
        </div>
      ) : null}

      {activeRect !== undefined &&
      activeValidation !== undefined &&
      (activeValidation.promptTitle !== undefined || activeValidation.prompt !== undefined) ? (
        <div
          className="cf-dv-prompt"
          style={{ left: activeRect.left, top: activeRect.top + activeRect.height + 4 }}
        >
          {activeValidation.promptTitle !== undefined ? <strong>{activeValidation.promptTitle}</strong> : null}
          {activeValidation.prompt !== undefined ? <span>{activeValidation.prompt}</span> : null}
        </div>
      ) : null}

      {activeRect !== undefined && activeLink !== undefined ? (
        <button
          type="button"
          className="cf-link-chip"
          style={{ left: activeRect.left, top: activeRect.top + activeRect.height + 4 }}
          title={activeLink.tooltip ?? activeLink.target}
          onClick={(event) => {
            event.stopPropagation();
            props.onOpenHyperlink(activeLink.target);
          }}
        >
          ↗ {activeLink.target}
        </button>
      ) : null}
    </div>
  );
}
