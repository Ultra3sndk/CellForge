/**
 * Visual overlay for cell comments/notes (corner indicator + hover tooltip + click-to-edit)
 * and in-cell SVG sparklines (line, column, win/loss).
 */

import {
  parseCellKey,
  resolveSparklineValues,
  type CommentModel,
  type SheetModel,
  type SparklineModel,
  type ThreadedCommentModel,
  type WorkbookModel,
} from '@cellforge/model';
import { useMemo, useState, type ReactElement } from 'react';

import { COLUMN_HEADER_HEIGHT, ROW_HEADER_WIDTH, columnOffset, rowOffset } from './chart-layout.js';
import type { GridCopy } from './i18n.js';
import { charactersToPixels, pointsToPixels } from './sizes.js';

/** Props of {@link CommentsSparklinesLayer}. */
export interface CommentsSparklinesLayerProps {
  copy: GridCopy;
  workbook: WorkbookModel;
  sheet: SheetModel;
  onEditComment?(cellRef: string): void;
  onEditThreadedComment?(cellRef: string): void;
}

interface CellRect {
  left: number;
  top: number;
  width: number;
  height: number;
}

function rectFor(sheet: SheetModel, a1: string): CellRect | undefined {
  const parsed = parseCellKey(a1);
  if (parsed === undefined) return undefined;
  if (sheet.hiddenRows.has(parsed.row) || sheet.hiddenCols.has(parsed.col)) return undefined;
  return {
    left: ROW_HEADER_WIDTH + columnOffset(sheet, parsed.col),
    top: COLUMN_HEADER_HEIGHT + rowOffset(sheet, parsed.row),
    width: charactersToPixels(sheet.colWidths.get(parsed.col) ?? sheet.defaultColWidth),
    height: pointsToPixels(sheet.rowHeights.get(parsed.row) ?? sheet.defaultRowHeight),
  };
}

function SparklineSvg(props: { sparkline: SparklineModel; values: (number | null)[]; width: number; height: number }): ReactElement | null {
  const { sparkline, values, width, height } = props;
  const nums = values.filter((v): v is number => v !== null);
  if (nums.length === 0) return null;

  const pad = 2;
  const w = Math.max(4, width - 2 * pad);
  const h = Math.max(4, height - 2 * pad);
  const min = Math.min(...nums);
  const max = Math.max(...nums);
  const span = max === min ? 1 : max - min;
  const mainColor = `#${sparkline.color ?? '0B6E4F'}`;
  const negColor = `#${sparkline.negativeColor ?? 'D14343'}`;
  const highColor = `#${sparkline.highPointColor ?? sparkline.color ?? '0B6E4F'}`;
  const lowColor = `#${sparkline.lowPointColor ?? sparkline.negativeColor ?? 'D14343'}`;

  if (sparkline.type === 'line') {
    const stepX = values.length > 1 ? w / (values.length - 1) : 0;
    const segments: string[] = [];
    let current: string[] = [];
    const points: { x: number; y: number; value: number }[] = [];
    values.forEach((v, idx) => {
      if (v === null) {
        if (current.length > 0) segments.push(current.join(' '));
        current = [];
        return;
      }
      const px = pad + idx * stepX;
      const py = pad + h - ((v - min) / span) * h;
      current.push(`${px.toFixed(1)},${py.toFixed(1)}`);
      points.push({ x: px, y: py, value: v });
    });
    if (current.length > 0) segments.push(current.join(' '));

    return (
      <svg width={width} height={height} className="cf-sparkline-svg">
        {segments.map((pts, idx) => (
          <polyline key={idx} points={pts} fill="none" stroke={mainColor} strokeWidth={1.5} strokeLinecap="round" strokeLinejoin="round" />
        ))}
        {sparkline.showMarkers === true
          ? points.map((pt, idx) => {
              const fill = pt.value === max ? highColor : pt.value === min ? lowColor : pt.value < 0 ? negColor : mainColor;
              return <circle key={idx} cx={pt.x} cy={pt.y} r={2} fill={fill} />;
            })
          : null}
      </svg>
    );
  }

  const slot = w / values.length;
  const barW = Math.max(1.5, slot * 0.72);
  const zeroY =
    sparkline.type === 'winLoss'
      ? pad + h / 2
      : min >= 0
        ? pad + h
        : max <= 0
          ? pad
          : pad + h - ((0 - min) / span) * h;

  return (
    <svg width={width} height={height} className="cf-sparkline-svg">
      {values.map((v, idx) => {
        if (v === null) return null;
        const bx = pad + idx * slot + (slot - barW) / 2;
        const fill =
          v === max && sparkline.highPointColor !== undefined
            ? highColor
            : v === min && sparkline.lowPointColor !== undefined
              ? lowColor
              : v < 0
                ? negColor
                : mainColor;
        if (sparkline.type === 'winLoss') {
          const bh = h * 0.44;
          const by = v >= 0 ? zeroY - bh : zeroY;
          return <rect key={idx} x={bx} y={by} width={barW} height={bh} fill={fill} rx={0.5} />;
        }
        const py = pad + h - ((v - min) / span) * h;
        const by = Math.min(py, zeroY);
        const bh = Math.max(1.5, Math.abs(py - zeroY));
        return <rect key={idx} x={bx} y={by} width={barW} height={bh} fill={fill} rx={0.5} />;
      })}
    </svg>
  );
}

/**
 * Renders comment corner indicators + hover tooltips and in-cell SVG sparklines.
 */
export function CommentsSparklinesLayer(props: CommentsSparklinesLayerProps): ReactElement | null {
  const { sheet, workbook, copy } = props;
  const [hoveredId, setHoveredId] = useState<string | undefined>(undefined);

  const comments = useMemo(() => {
    const out: { comment: CommentModel; rect: CellRect }[] = [];
    for (const comment of sheet.comments ?? []) {
      const rect = rectFor(sheet, comment.ref);
      if (rect !== undefined) out.push({ comment, rect });
    }
    return out;
  }, [sheet]);

  const threaded = useMemo(() => {
    const out: { thread: ThreadedCommentModel; rect: CellRect }[] = [];
    const seenCells = new Set<string>();
    for (const thread of sheet.threadedComments ?? []) {
      if (seenCells.has(thread.cell)) continue;
      seenCells.add(thread.cell);
      const rect = rectFor(sheet, thread.cell);
      if (rect !== undefined) out.push({ thread, rect });
    }
    return out;
  }, [sheet]);

  const sparklines = useMemo(() => {
    const out: { sparkline: SparklineModel; rect: CellRect; values: (number | null)[] }[] = [];
    for (const sparkline of sheet.sparklines ?? []) {
      const rect = rectFor(sheet, sparkline.cell);
      if (rect === undefined) continue;
      out.push({ sparkline, rect, values: resolveSparklineValues(workbook, sheet, sparkline) });
    }
    return out;
  }, [sheet, workbook]);

  if (comments.length === 0 && threaded.length === 0 && sparklines.length === 0) return null;

  return (
    <div className="cf-annotations-layer">
      {sparklines.map(({ sparkline, rect, values }) => (
        <div
          key={sparkline.id}
          className="cf-sparkline-cell"
          style={{ left: rect.left, top: rect.top, width: rect.width, height: rect.height }}
        >
          <SparklineSvg sparkline={sparkline} values={values} width={rect.width} height={rect.height} />
        </div>
      ))}

      {comments.map(({ comment, rect }) => {
        const showBox = comment.visible === true || hoveredId === comment.id;
        return (
          <div
            key={comment.id}
            className="cf-comment-anchor"
            style={{ left: rect.left + Math.max(0, rect.width - 9), top: rect.top }}
            onMouseEnter={() => setHoveredId(comment.id)}
            onMouseLeave={() => setHoveredId((curr) => (curr === comment.id ? undefined : curr))}
          >
            <button
              type="button"
              className="cf-comment-triangle"
              aria-label={`${copy.commentEditHint} (${comment.ref})`}
              title={copy.commentEditHint}
              onClick={(event) => {
                event.stopPropagation();
                props.onEditComment?.(comment.ref);
              }}
            />
            {showBox ? (
              <div className="cf-comment-tooltip" role="note">
                {comment.author ? <strong className="cf-comment-author">{comment.author}</strong> : null}
                <span className="cf-comment-body">{comment.text}</span>
              </div>
            ) : null}
          </div>
        );
      })}

      {threaded.map(({ thread, rect }) => {
        const showBox = hoveredId === `tc-${thread.id}`;
        return (
          <div
            key={`tc-${thread.id}`}
            className="cf-comment-anchor"
            style={{ left: rect.left + Math.max(0, rect.width - 9), top: rect.top }}
            onMouseEnter={() => setHoveredId(`tc-${thread.id}`)}
            onMouseLeave={() => setHoveredId((curr) => (curr === `tc-${thread.id}` ? undefined : curr))}
          >
            <button
              type="button"
              className="cf-threaded-triangle"
              aria-label={`${copy.threadedEditHint} (${thread.cell})`}
              title={copy.threadedEditHint}
              onClick={(event) => {
                event.stopPropagation();
                props.onEditThreadedComment?.(thread.cell);
              }}
            />
            {showBox ? (
              <div className="cf-comment-tooltip" role="note">
                <strong className="cf-comment-author">
                  {thread.author}
                  {thread.replies.length > 0 ? ` (+${thread.replies.length})` : ''}
                </strong>
                <span className="cf-comment-body">{thread.text}</span>
              </div>
            ) : null}
          </div>
        );
      })}
    </div>
  );
}
