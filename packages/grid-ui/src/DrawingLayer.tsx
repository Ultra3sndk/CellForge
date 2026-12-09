/**
 * Movable / resizable overlay for worksheet drawings (bitmap images and vector shapes).
 */

import type { DrawingObjectModel, DrawingShapePreset, SheetModel } from '@cellforge/model';
import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement } from 'react';

import {
  COLUMN_HEADER_HEIGHT,
  ROW_HEADER_WIDTH,
  anchorFromBox,
  columnOffset,
  emuToPixels,
  rowOffset,
  type ChartBox,
} from './chart-layout.js';
import type { GridCopy } from './i18n.js';

/** Props of {@link DrawingLayer}. */
export interface DrawingLayerProps {
  copy: GridCopy;
  sheet: SheetModel;
  onChange(drawings: DrawingObjectModel[]): void;
  onEdit(drawing: DrawingObjectModel): void;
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

function drawingBox(sheet: SheetModel, drawing: DrawingObjectModel): ChartBox {
  const from = drawing.anchor.from;
  const left = ROW_HEADER_WIDTH + columnOffset(sheet, from.col) + emuToPixels(from.colOff);
  const top = COLUMN_HEADER_HEIGHT + rowOffset(sheet, from.row) + emuToPixels(from.rowOff);
  if (drawing.anchor.kind === 'twoCell' && drawing.anchor.to !== undefined) {
    const to = drawing.anchor.to;
    const right = ROW_HEADER_WIDTH + columnOffset(sheet, to.col) + emuToPixels(to.colOff);
    const bottom = COLUMN_HEADER_HEIGHT + rowOffset(sheet, to.row) + emuToPixels(to.rowOff);
    return { left, top, width: Math.max(24, right - left), height: Math.max(24, bottom - top) };
  }
  return {
    left,
    top,
    width: Math.max(24, emuToPixels(drawing.anchor.ext?.cx ?? 1_828_800)),
    height: Math.max(24, emuToPixels(drawing.anchor.ext?.cy ?? 914_400)),
  };
}

function bytesToDataUrl(data: Uint8Array, format: string): string {
  const mime =
    format === 'jpeg'
      ? 'image/jpeg'
      : format === 'gif'
        ? 'image/gif'
        : format === 'bmp'
          ? 'image/bmp'
          : 'image/png';
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < data.length; i += chunkSize) {
    binary += String.fromCharCode(...data.subarray(i, Math.min(data.length, i + chunkSize)));
  }
  return `data:${mime};base64,${btoa(binary)}`;
}

function shapePath(preset: DrawingShapePreset, w: number, h: number): ReactElement {
  const m = 2;
  const rw = Math.max(4, w - 2 * m);
  const rh = Math.max(4, h - 2 * m);
  switch (preset) {
    case 'roundRect':
      return <rect x={m} y={m} width={rw} height={rh} rx={Math.min(14, rw * 0.2, rh * 0.2)} />;
    case 'ellipse':
      return <ellipse cx={w / 2} cy={h / 2} rx={rw / 2} ry={rh / 2} />;
    case 'triangle':
      return <polygon points={`${w / 2},${m} ${w - m},${h - m} ${m},${h - m}`} />;
    case 'diamond':
      return <polygon points={`${w / 2},${m} ${w - m},${h / 2} ${w / 2},${h - m} ${m},${h / 2}`} />;
    case 'rightArrow':
      return (
        <polygon
          points={`${m},${h * 0.3} ${w * 0.62},${h * 0.3} ${w * 0.62},${m} ${w - m},${h / 2} ${w * 0.62},${h - m} ${w * 0.62},${h * 0.7} ${m},${h * 0.7}`}
        />
      );
    case 'leftArrow':
      return (
        <polygon
          points={`${w - m},${h * 0.3} ${w * 0.38},${h * 0.3} ${w * 0.38},${m} ${m},${h / 2} ${w * 0.38},${h - m} ${w * 0.38},${h * 0.7} ${w - m},${h * 0.7}`}
        />
      );
    case 'upArrow':
      return (
        <polygon
          points={`${w * 0.3},${h - m} ${w * 0.3},${h * 0.38} ${m},${h * 0.38} ${w / 2},${m} ${w - m},${h * 0.38} ${w * 0.7},${h * 0.38} ${w * 0.7},${h - m}`}
        />
      );
    case 'downArrow':
      return (
        <polygon
          points={`${w * 0.3},${m} ${w * 0.3},${h * 0.62} ${m},${h * 0.62} ${w / 2},${h - m} ${w - m},${h * 0.62} ${w * 0.7},${h * 0.62} ${w * 0.7},${m}`}
        />
      );
    case 'star5': {
      const cx = w / 2;
      const cy = h / 2;
      const outerR = Math.min(rw, rh) / 2;
      const innerR = outerR * 0.4;
      const pts: string[] = [];
      for (let i = 0; i < 10; i += 1) {
        const angle = -Math.PI / 2 + (i * Math.PI) / 5;
        const r = i % 2 === 0 ? outerR : innerR;
        pts.push(`${(cx + r * Math.cos(angle)).toFixed(1)},${(cy + r * Math.sin(angle)).toFixed(1)}`);
      }
      return <polygon points={pts.join(' ')} />;
    }
    case 'rect':
    default:
      return <rect x={m} y={m} width={rw} height={rh} />;
  }
}

/**
 * Renders every image and vector shape of the active worksheet as interactive overlays.
 */
export function DrawingLayer(props: DrawingLayerProps): ReactElement | null {
  const drawings = props.sheet.drawings ?? [];
  const [selectedId, setSelectedId] = useState<string | undefined>(undefined);
  const [drag, setDrag] = useState<DragState | undefined>(undefined);
  const dragRef = useRef<DragState | undefined>(undefined);
  const propsRef = useRef(props);
  propsRef.current = props;
  const dragging = drag !== undefined;

  const imageUrls = useMemo(() => {
    const map = new Map<string, string>();
    for (const drawing of drawings) {
      if (drawing.kind === 'image' && drawing.image !== undefined) {
        map.set(drawing.id, bytesToDataUrl(drawing.image.data, drawing.image.format));
      }
    }
    return map;
  }, [drawings]);

  const commitBox = useCallback((drawingId: string, box: ChartBox) => {
    const currentProps = propsRef.current;
    const list = currentProps.sheet.drawings ?? [];
    const next = list.map((d) => (d.id === drawingId ? { ...d, anchor: anchorFromBox(currentProps.sheet, box) } : d));
    currentProps.onChange(next);
  }, []);

  useEffect(() => {
    if (!dragging) return;
    const onMove = (event: MouseEvent): void => {
      const current = dragRef.current;
      if (current === undefined) return;
      const next: DragState = { ...current, currentX: event.clientX, currentY: event.clientY };
      dragRef.current = next;
      setDrag(next);
    };
    const onUp = (event: MouseEvent): void => {
      const current = dragRef.current;
      dragRef.current = undefined;
      setDrag(undefined);
      if (current === undefined) return;
      if (event.clientX === current.startX && event.clientY === current.startY) return;
      commitBox(
        current.id,
        draggedBox(current.origin, current.mode, current.startX, current.startY, event.clientX, event.clientY),
      );
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
    return () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
  }, [commitBox, dragging]);

  if (drawings.length === 0) return null;

  return (
    <div className="cf-drawing-layer">
      {drawings.map((drawing) => {
        const base = drawingBox(props.sheet, drawing);
        const box =
          drag?.id === drawing.id
            ? draggedBox(drag.origin, drag.mode, drag.startX, drag.startY, drag.currentX, drag.currentY)
            : base;
        const selected = selectedId === drawing.id;
        return (
          <div
            key={drawing.id}
            className={`cf-drawing-item${selected ? ' cf-drawing-selected' : ''}`}
            style={{ left: box.left, top: box.top, width: box.width, height: box.height }}
            title={props.copy.drawingEditHint}
            onMouseDown={(event) => {
              event.preventDefault();
              event.stopPropagation();
              setSelectedId(drawing.id);
              const nextDrag: DragState = {
                id: drawing.id,
                mode: 'move',
                startX: event.clientX,
                startY: event.clientY,
                origin: base,
                currentX: event.clientX,
                currentY: event.clientY,
              };
              dragRef.current = nextDrag;
              setDrag(nextDrag);
            }}
            onDoubleClick={(event) => {
              event.preventDefault();
              event.stopPropagation();
              props.onEdit(drawing);
            }}
          >
            {drawing.kind === 'image' ? (
              <img
                src={imageUrls.get(drawing.id) ?? ''}
                alt={drawing.description ?? drawing.name}
                className="cf-drawing-img"
                draggable={false}
              />
            ) : (
              <svg width={box.width} height={box.height} className="cf-drawing-svg">
                <g
                  fill={drawing.shape?.fill ? `#${drawing.shape.fill.replace(/^#/, '')}` : '#4472C4'}
                  stroke={drawing.shape?.line ? `#${drawing.shape.line.replace(/^#/, '')}` : '#2F5597'}
                  strokeWidth={Math.max(1, (drawing.shape?.lineWidth ?? 12_700) / 9_525)}
                >
                  {shapePath(drawing.shape?.preset ?? 'rect', box.width, box.height)}
                </g>
                {drawing.shape?.text ? (
                  <text
                    x={box.width / 2}
                    y={box.height / 2 + 4}
                    textAnchor="middle"
                    fill="#ffffff"
                    fontSize={12}
                    fontWeight={600}
                  >
                    {drawing.shape.text}
                  </text>
                ) : null}
              </svg>
            )}
            {selected ? (
              <button
                type="button"
                className="cf-chart-handle"
                aria-label={props.copy.drawingResize}
                onMouseDown={(event) => {
                  event.preventDefault();
                  event.stopPropagation();
                  const nextDrag: DragState = {
                    id: drawing.id,
                    mode: 'resize',
                    startX: event.clientX,
                    startY: event.clientY,
                    origin: base,
                    currentX: event.clientX,
                    currentY: event.clientY,
                  };
                  dragRef.current = nextDrag;
                  setDrag(nextDrag);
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
    width: Math.max(32, origin.width + dx),
    height: Math.max(24, origin.height + dy),
  };
}
