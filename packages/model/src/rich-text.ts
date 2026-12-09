/**
 * Intra-cell rich text (`RichTextRunModel[]`) helpers.
 *
 * Pure domain module (zero DOM / Node imports). Plain text is always kept in
 * `cell.v` so formulas, search, CSV export, and Univer grid cells remain coherent.
 */

import { parseCellKey, toCellKey, type CellKey } from './address.js';
import { normalizeRgbHex } from './rules.js';
import type { CellModel, RichTextRunModel, SheetModel } from './types.js';
import { setCell } from './workbook.js';

/** Deep-clones an array of rich text runs. */
export function cloneRichTextRuns(runs: readonly RichTextRunModel[]): RichTextRunModel[] {
  return runs.map((run) => ({ ...run }));
}

/** Concatenates the plain text across all rich text runs. */
export function plainTextFromRuns(runs: readonly RichTextRunModel[]): string {
  return runs.map((run) => run.text).join('');
}

function sameRunStyle(a: RichTextRunModel, b: RichTextRunModel): boolean {
  return (
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.underline === b.underline &&
    a.strike === b.strike &&
    a.color === b.color &&
    a.fontName === b.fontName &&
    a.fontSize === b.fontSize
  );
}

/** Normalizes runs, dropping empty runs, canonicalizing `#RRGGBB` colours, and merging adjacent identical runs. */
export function normalizeRichTextRuns(runs: readonly RichTextRunModel[]): RichTextRunModel[] {
  const out: RichTextRunModel[] = [];
  for (const run of runs) {
    if (run.text === '') continue;
    const rawHex = normalizeRgbHex(run.color);
    const color = rawHex === undefined ? undefined : `#${rawHex}`;
    const cleaned: RichTextRunModel = {
      text: run.text,
      ...(run.bold === true ? { bold: true } : {}),
      ...(run.italic === true ? { italic: true } : {}),
      ...(run.underline === true ? { underline: true } : {}),
      ...(run.strike === true ? { strike: true } : {}),
      ...(color === undefined ? {} : { color }),
      ...(run.fontName !== undefined && run.fontName.trim() !== '' ? { fontName: run.fontName.trim() } : {}),
      ...(run.fontSize !== undefined && Number.isFinite(run.fontSize) && run.fontSize > 0
        ? { fontSize: run.fontSize }
        : {}),
    };
    const prev = out[out.length - 1];
    if (prev !== undefined && sameRunStyle(prev, cleaned)) {
      prev.text += cleaned.text;
    } else {
      out.push(cleaned);
    }
  }
  return out;
}

/** Sets multi-run rich text on `cellKey`, syncing `cell.v` to the concatenated plain text. */
export function setCellRichText(sheet: SheetModel, cellKey: CellKey, runs: readonly RichTextRunModel[]): CellModel {
  const ref = parseCellKey(cellKey);
  if (ref === undefined) throw new Error(`Invalid cell address: ${cellKey}`);
  const canonical = toCellKey(ref);
  const normalized = normalizeRichTextRuns(runs);
  const existing = sheet.cells.get(canonical);
  const plain = plainTextFromRuns(normalized);
  const next: CellModel =
    existing === undefined
      ? { t: 's', v: plain }
      : { ...existing, t: 's', v: plain };
  delete next.f;
  delete next.F;
  delete next.D;
  delete next.w;
  if (normalized.length > 0) next.richText = normalized;
  else delete next.richText;
  setCell(sheet, canonical, next);
  return next;
}

/** Strips rich text runs from `cellKey` while keeping its plain text value. */
export function clearCellRichText(sheet: SheetModel, cellKey: CellKey): boolean {
  const ref = parseCellKey(cellKey);
  if (ref === undefined) return false;
  const canonical = toCellKey(ref);
  const existing = sheet.cells.get(canonical);
  if (existing?.richText === undefined) return false;
  const next: CellModel = { ...existing };
  delete next.richText;
  sheet.cells.set(canonical, next);
  return true;
}
