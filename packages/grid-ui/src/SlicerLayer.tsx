/**
 * Interactive floating pivot table slicer cards rendered on top of the worksheet.
 *
 * Clicking a value pill filters the linked pivot table immediately; clicking
 * the clear-filter button restores all values; dragging the header moves the
 * slicer card across the grid.
 */

import {
  cloneWorkbook,
  findPivotById,
  moveSlicer,
  pivotDistinctFieldValues,
  removeSlicer,
  updateSlicerSelection,
  type SheetModel,
  type SlicerModel,
  type WorkbookModel,
} from '@cellforge/model';
import { useMemo, useRef, type MouseEvent as ReactMouseEvent, type ReactElement } from 'react';

import { COLUMN_HEADER_HEIGHT, ROW_HEADER_WIDTH, columnOffset, rowOffset } from './chart-layout.js';
import type { GridCopy } from './i18n.js';

/** Props of {@link SlicerLayer}. */
export interface SlicerLayerProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheet: SheetModel;
  onCommitWorkbook(next: WorkbookModel): void;
}

/**
 * Renders floating interactive slicer cards for `sheet.slicers`.
 */
export function SlicerLayer(props: SlicerLayerProps): ReactElement | null {
  const { sheet, workbook, copy } = props;
  const slicers = sheet.slicers ?? [];
  const dragRef = useRef<{
    slicerId: string;
    startX: number;
    startY: number;
    originCol: number;
    originRow: number;
  } | null>(null);

  const cards = useMemo(() => {
    return slicers.map((slicer) => {
      const found = findPivotById(workbook, slicer.pivotId);
      const values =
        found === undefined
          ? []
          : pivotDistinctFieldValues(workbook, found.sheet, found.pivot, slicer.field);
      const left = ROW_HEADER_WIDTH + columnOffset(sheet, slicer.anchor.col);
      const top = COLUMN_HEADER_HEIGHT + rowOffset(sheet, slicer.anchor.row);
      return { slicer, values, left, top };
    });
  }, [sheet, slicers, workbook]);

  if (cards.length === 0) return null;

  const toggleValue = (slicer: SlicerModel, val: string, multi: boolean): void => {
    const next = cloneWorkbook(workbook);
    const targetSheet = next.sheets.find((entry) => entry.id === sheet.id);
    if (targetSheet === undefined) return;
    const current = slicer.selectedValues ?? [];
    let updated: string[] | undefined;
    if (multi) {
      const set = new Set(current);
      if (set.has(val)) set.delete(val);
      else set.add(val);
      updated = set.size === 0 ? undefined : [...set];
    } else if (current.length === 1 && current[0] === val) {
      updated = undefined;
    } else {
      updated = [val];
    }
    if (updateSlicerSelection(next, targetSheet, slicer.id, updated)) {
      props.onCommitWorkbook(next);
    }
  };

  const clearSelection = (slicer: SlicerModel): void => {
    const next = cloneWorkbook(workbook);
    const targetSheet = next.sheets.find((entry) => entry.id === sheet.id);
    if (targetSheet === undefined) return;
    if (updateSlicerSelection(next, targetSheet, slicer.id, undefined)) {
      props.onCommitWorkbook(next);
    }
  };

  const deleteSlicer = (slicer: SlicerModel): void => {
    const next = cloneWorkbook(workbook);
    const targetSheet = next.sheets.find((entry) => entry.id === sheet.id);
    if (targetSheet === undefined) return;
    if (removeSlicer(next, targetSheet, slicer.id)) {
      props.onCommitWorkbook(next);
    }
  };

  const startDrag = (event: ReactMouseEvent<HTMLElement>, slicer: SlicerModel): void => {
    event.stopPropagation();
    dragRef.current = {
      slicerId: slicer.id,
      startX: event.clientX,
      startY: event.clientY,
      originCol: slicer.anchor.col,
      originRow: slicer.anchor.row,
    };
    const onUp = (upEvent: MouseEvent): void => {
      window.removeEventListener('mouseup', onUp);
      const drag = dragRef.current;
      dragRef.current = null;
      if (drag === null) return;
      const dx = upEvent.clientX - drag.startX;
      const dy = upEvent.clientY - drag.startY;
      if (Math.abs(dx) < 6 && Math.abs(dy) < 6) return;
      const next = cloneWorkbook(workbook);
      const targetSheet = next.sheets.find((entry) => entry.id === sheet.id);
      if (targetSheet === undefined) return;
      const colDelta = Math.round(dx / 72);
      const rowDelta = Math.round(dy / 22);
      moveSlicer(targetSheet, drag.slicerId, {
        col: Math.max(0, drag.originCol + colDelta),
        row: Math.max(0, drag.originRow + rowDelta),
      });
      props.onCommitWorkbook(next);
    };
    window.addEventListener('mouseup', onUp);
  };

  return (
    <div className="cf-slicer-layer">
      {cards.map(({ slicer, values, left, top }) => {
        const active = new Set(slicer.selectedValues ?? []);
        const hasFilter = active.size > 0;
        return (
          <section
            key={slicer.id}
            className="cf-slicer-card"
            aria-label={slicer.name}
            style={{
              left,
              top,
              width: slicer.anchor.widthPx,
              minHeight: slicer.anchor.heightPx,
            }}
            onMouseDown={(e) => e.stopPropagation()}
            onClick={(e) => e.stopPropagation()}
          >
            <header className="cf-slicer-header" onMouseDown={(e) => startDrag(e, slicer)}>
              <span className="cf-slicer-title">{slicer.name}</span>
              <div className="cf-slicer-actions">
                {hasFilter ? (
                  <button
                    type="button"
                    className="cf-slicer-icon-btn"
                    title={copy.slicerClearFilter}
                    aria-label={copy.slicerClearFilter}
                    onClick={() => clearSelection(slicer)}
                  >
                    ↺
                  </button>
                ) : null}
                <button
                  type="button"
                  className="cf-slicer-icon-btn"
                  title={copy.dialogRemove}
                  aria-label={copy.dialogRemove}
                  onClick={() => deleteSlicer(slicer)}
                >
                  ×
                </button>
              </div>
            </header>
            <div
              className="cf-slicer-grid"
              style={{
                gridTemplateColumns: `repeat(${slicer.columns ?? 1}, minmax(0, 1fr))`,
              }}
            >
              {values.map((val) => {
                const selected = !hasFilter || active.has(val);
                return (
                  <button
                    key={val}
                    type="button"
                    className={`cf-slicer-item${selected ? ' cf-slicer-item-on' : ''}`}
                    aria-pressed={selected}
                    onClick={(e) => toggleValue(slicer, val, e.ctrlKey || e.metaKey || e.shiftKey)}
                  >
                    {val}
                  </button>
                );
              })}
            </div>
          </section>
        );
      })}
    </div>
  );
}
