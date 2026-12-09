/**
 * SVG overlay for Formula Auditing arrows (precedents in blue, dependents in
 * emerald) and optional Show-Formulas (`Cmd/Ctrl+\``) formula badges on top of
 * the active worksheet.
 */

import { parseCellKey, type SheetModel } from '@cellforge/model';
import { useMemo, type ReactElement } from 'react';

import { COLUMN_HEADER_HEIGHT, ROW_HEADER_WIDTH, columnOffset, rowOffset } from './chart-layout.js';
import { charactersToPixels, pointsToPixels } from './sizes.js';

/** One formula audit dependency arrow drawn on the active sheet. */
export interface AuditArrow {
  /** Worksheet the arrow belongs to. */
  sheetName: string;
  /** Origin cell (0-based). */
  fromRow: number;
  fromCol: number;
  /** Destination cell (0-based). */
  toRow: number;
  toCol: number;
  /** Precedents render in blue; dependents render in emerald. */
  kind: 'precedent' | 'dependent';
}

/** Props of {@link AuditLayer}. */
export interface AuditLayerProps {
  sheet: SheetModel;
  arrows?: readonly AuditArrow[];
}

function cellCenter(sheet: SheetModel, row: number, col: number): { x: number; y: number } | undefined {
  if (sheet.hiddenRows.has(row) || sheet.hiddenCols.has(col)) return undefined;
  const x =
    ROW_HEADER_WIDTH +
    columnOffset(sheet, col) +
    charactersToPixels(sheet.colWidths.get(col) ?? sheet.defaultColWidth) / 2;
  const y =
    COLUMN_HEADER_HEIGHT +
    rowOffset(sheet, row) +
    pointsToPixels(sheet.rowHeights.get(row) ?? sheet.defaultRowHeight) / 2;
  return { x, y };
}

/**
 * Renders formula-audit SVG arrows and Show-Formulas overlays for the active sheet.
 */
export function AuditLayer(props: AuditLayerProps): ReactElement | null {
  const { sheet, arrows } = props;

  const sheetArrows = useMemo(() => {
    if (arrows === undefined || arrows.length === 0) return [];
    const targetLower = sheet.name.toLowerCase();
    const out: { x1: number; y1: number; x2: number; y2: number; kind: 'precedent' | 'dependent'; key: string }[] = [];
    arrows.forEach((arrow, index) => {
      if (arrow.sheetName.toLowerCase() !== targetLower) return;
      const from = cellCenter(sheet, arrow.fromRow, arrow.fromCol);
      const to = cellCenter(sheet, arrow.toRow, arrow.toCol);
      if (from === undefined || to === undefined) return;
      out.push({
        x1: from.x,
        y1: from.y,
        x2: to.x,
        y2: to.y,
        kind: arrow.kind,
        key: `${arrow.kind}-${String(index)}-${String(arrow.fromRow)}-${String(arrow.fromCol)}-${String(arrow.toRow)}-${String(arrow.toCol)}`,
      });
    });
    return out;
  }, [arrows, sheet]);

  const formulaBadges = useMemo(() => {
    if (sheet.showFormulas !== true) return [];
    const items: { key: string; left: number; top: number; width: number; height: number; formula: string }[] = [];
    for (const [key, cell] of sheet.cells) {
      if (cell.f === undefined || cell.f.trim() === '') continue;
      const parsed = parseCellKey(key);
      if (parsed === undefined) continue;
      if (sheet.hiddenRows.has(parsed.row) || sheet.hiddenCols.has(parsed.col)) continue;
      items.push({
        key,
        left: ROW_HEADER_WIDTH + columnOffset(sheet, parsed.col),
        top: COLUMN_HEADER_HEIGHT + rowOffset(sheet, parsed.row),
        width: charactersToPixels(sheet.colWidths.get(parsed.col) ?? sheet.defaultColWidth),
        height: pointsToPixels(sheet.rowHeights.get(parsed.row) ?? sheet.defaultRowHeight),
        formula: `=${cell.f}`,
      });
      if (items.length >= 250) break;
    }
    return items;
  }, [sheet]);

  if (sheetArrows.length === 0 && formulaBadges.length === 0) return null;

  return (
    <div className="cf-audit-layer" aria-hidden="true">
      {formulaBadges.map((badge) => (
        <div
          key={badge.key}
          className="cf-formula-badge"
          style={{
            left: `${String(badge.left)}px`,
            top: `${String(badge.top)}px`,
            width: `${String(badge.width)}px`,
            height: `${String(badge.height)}px`,
          }}
          title={badge.formula}
        >
          {badge.formula}
        </div>
      ))}
      {sheetArrows.length > 0 ? (
        <svg className="cf-audit-svg" width="100%" height="100%">
          <defs>
            <marker id="cf-arrow-precedent" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto">
              <path d="M0,1 L8,4 L0,7 Z" fill="#2563eb" />
            </marker>
            <marker id="cf-arrow-dependent" markerWidth="8" markerHeight="8" refX="7" refY="4" orient="auto">
              <path d="M0,1 L8,4 L0,7 Z" fill="#059669" />
            </marker>
          </defs>
          {sheetArrows.map((arrow) => {
            const color = arrow.kind === 'precedent' ? '#2563eb' : '#059669';
            const marker = arrow.kind === 'precedent' ? 'url(#cf-arrow-precedent)' : 'url(#cf-arrow-dependent)';
            return (
              <g key={arrow.key}>
                <circle cx={arrow.x1} cy={arrow.y1} r={3.5} fill={color} />
                <line
                  x1={arrow.x1}
                  y1={arrow.y1}
                  x2={arrow.x2}
                  y2={arrow.y2}
                  stroke={color}
                  strokeWidth={1.75}
                  markerEnd={marker}
                />
              </g>
            );
          })}
        </svg>
      ) : null}
    </div>
  );
}
