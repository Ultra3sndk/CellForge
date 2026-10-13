/**
 * Movable / resizable chart overlay on top of the grid.
 */

import type { ChartModel, SheetModel, WorkbookModel } from '@cellforge/model';
import { useCallback, useEffect, useState, type ReactElement } from 'react';

import { resolveChartData } from './chart-data.js';
import { anchorFromBox, chartBox, type ChartBox } from './chart-layout.js';
import { ChartSvg } from './chart-svg.js';
import type { GridCopy } from './i18n.js';

/** Props of {@link ChartLayer}. */
export interface ChartLayerProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheet: SheetModel;
  onChange(charts: ChartModel[]): void;
  onEdit(chart: ChartModel): void;
}

type DragState = {
  id: string;
  mode: 'move' | 'resize';
  startX: number;
  startY: number;
  origin: ChartBox;
  currentX: number;
  currentY: number;
};

/**
 * Paints every chart of the active sheet.
 *
 * @param props Workbook, sheet, and change callbacks.
 * @returns The overlay.
 */
export function ChartLayer(props: ChartLayerProps): ReactElement | null {
  const charts = props.sheet.charts ?? [];
  const [selectedId, setSelectedId] = useState<string | undefined>(undefined);
  const [drag, setDrag] = useState<DragState | undefined>(undefined);

  const commitBox = useCallback(
    (chartId: string, box: ChartBox) => {
      const next = charts.map((chart) =>
        chart.id === chartId ? { ...chart, anchor: anchorFromBox(props.sheet, box) } : chart,
      );
      props.onChange(next);
    },
    [charts, props],
  );

  useEffect(() => {
    if (drag === undefined) return;
    const onMove = (event: MouseEvent): void => {
      setDrag((current) =>
        current === undefined
          ? undefined
          : { ...current, currentX: event.clientX, currentY: event.clientY },
      );
    };
    const onUp = (event: MouseEvent): void => {
      setDrag((current) => {
        if (current === undefined) return undefined;
        commitBox(
          current.id,
          draggedBox(current.origin, current.mode, current.startX, current.startY, event.clientX, event.clientY),
        );
        return undefined;
      });
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [commitBox, drag]);

  if (charts.length === 0) return null;

  return (
    <div className="cf-chart-layer">
      {charts.map((chart) => {
        const base = chartBox(props.sheet, chart);
        const box =
          drag?.id === chart.id
            ? draggedBox(drag.origin, drag.mode, drag.startX, drag.startY, drag.currentX, drag.currentY)
            : base;
        const series = resolveChartData(props.workbook, props.sheet, chart);
        const selected = selectedId === chart.id;
        return (
          <div
            key={chart.id}
            className={`cf-chart${selected ? ' cf-chart-selected' : ''}`}
            style={{ left: box.left, top: box.top, width: box.width, height: box.height }}
            onMouseDown={(event) => {
              event.preventDefault();
              event.stopPropagation();
              setSelectedId(chart.id);
              setDrag({
                id: chart.id,
                mode: 'move',
                startX: event.clientX,
                startY: event.clientY,
                origin: base,
                currentX: event.clientX,
                currentY: event.clientY,
              });
            }}
            onDoubleClick={(event) => {
              event.preventDefault();
              if (chart.editable) props.onEdit(chart);
            }}
            title={chart.editable ? props.copy.chartEditHint : props.copy.chartUnsupported}
          >
            <ChartSvg chart={chart} series={series} width={box.width} height={box.height} />
            {selected ? (
              <button
                type="button"
                className="cf-chart-handle"
                aria-label={props.copy.chartResize}
                onMouseDown={(event) => {
                  event.preventDefault();
                  event.stopPropagation();
                  setDrag({
                    id: chart.id,
                    mode: 'resize',
                    startX: event.clientX,
                    startY: event.clientY,
                    origin: base,
                    currentX: event.clientX,
                    currentY: event.clientY,
                  });
                }}
              />
            ) : null}
          </div>
        );
      })}
    </div>
  );
}

function draggedBox(
  origin: ChartBox,
  mode: 'move' | 'resize',
  startX: number,
  startY: number,
  currentX: number,
  currentY: number,
): ChartBox {
  const dx = currentX - startX;
  const dy = currentY - startY;
  if (mode === 'move') {
    return { ...origin, left: Math.max(0, origin.left + dx), top: Math.max(0, origin.top + dy) };
  }
  return {
    ...origin,
    width: Math.max(80, origin.width + dx),
    height: Math.max(60, origin.height + dy),
  };
}
