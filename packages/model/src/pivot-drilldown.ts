/**
 * Pivot table drill-down sheet generator.
 *
 * Extracts the underlying source rows matching a pivot table (and optional
 * row/column label slice) into a newly formatted worksheet inside the workbook.
 */

import { toCellKey } from './address.js';
import { extractPivotDrillDownRows } from './pivots.js';
import { internStyle } from './styles.js';
import type { PivotTableModel, SheetModel, WorkbookModel } from './types.js';
import { addSheet, writeRows } from './workbook.js';

/**
 * Creates a new worksheet containing the source rows behind `pivot` (or behind
 * a specific row/column bucket of `pivot`), with styled headers.
 */
export function createPivotDrillDownSheet(
  workbook: WorkbookModel,
  sheet: SheetModel,
  pivot: PivotTableModel,
  filter: { rowLabels?: Record<string, string>; colLabels?: Record<string, string> } = {},
  sheetBaseName?: string,
): SheetModel {
  const { headers, rows } = extractPivotDrillDownRows(workbook, sheet, pivot, filter);
  const detailSheet = addSheet(workbook, sheetBaseName ?? `${pivot.name} Details`);
  if (headers.length === 0) return detailSheet;

  writeRows(detailSheet, { row: 0, col: 0 }, [headers, ...rows]);
  const headerStyle = internStyle(workbook.styles, {
    font: { bold: true, color: 'FFFFFFFF' },
    fill: { pattern: 'solid', fgColor: 'FF0B6E4F' },
  });
  for (let col = 0; col < headers.length; col += 1) {
    const key = toCellKey({ row: 0, col });
    const cell = detailSheet.cells.get(key);
    if (cell !== undefined) cell.s = headerStyle;
    const maxLen = Math.max(
      headers[col]!.length,
      ...rows.slice(0, 200).map((r) => (r[col] === null || r[col] === undefined ? 0 : String(r[col]).length)),
    );
    detailSheet.colWidths.set(col, Math.min(36, Math.max(10, maxLen + 3)));
  }
  detailSheet.panes = { frozenRows: 1, frozenCols: 0 };
  return detailSheet;
}
