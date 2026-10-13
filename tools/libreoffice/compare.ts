/**
 * Cell-value comparison for the LibreOffice differential harness.
 *
 * Matches the roadmap contract: float tolerance 1e-9, strict equality on text
 * and errors. Styles and structure are out of scope here — openpyxl and the
 * corpus already cover those axes; this harness asks only whether calculated
 * values survive a foreign recalculation.
 */

import type { CellModel, WorkbookModel } from '@cellforge/model';

/** Relative tolerance on floats, the one the roadmap commits to. */
export const FLOAT_TOLERANCE = 1e-9;

/** One cell whose values diverge after LibreOffice recalculation. */
export interface ValueDifference {
  where: string;
  detail: string;
}

/**
 * Compares calculated / cached cell values between two models.
 *
 * Formula *text* is ignored: LibreOffice may rewrite a formula while keeping the
 * same value, and this harness measures values, not syntax.
 *
 * @param expected Model written by CellForge (before LO).
 * @param actual Model read back after LibreOffice re-saved the file.
 * @returns Differences, empty when values match within tolerance.
 */
export function compareCellValues(expected: WorkbookModel, actual: WorkbookModel): ValueDifference[] {
  const differences: ValueDifference[] = [];
  const sheetCount = Math.max(expected.sheets.length, actual.sheets.length);
  for (let index = 0; index < sheetCount; index += 1) {
    const left = expected.sheets[index];
    const right = actual.sheets[index];
    if (left === undefined || right === undefined) {
      differences.push({
        where: `sheet[${String(index)}]`,
        detail: `sheet count ${String(expected.sheets.length)} → ${String(actual.sheets.length)}`,
      });
      continue;
    }
    const name = left.name;
    const keys = new Set([...left.cells.keys(), ...right.cells.keys()]);
    for (const key of keys) {
      const diff = cellDifference(left.cells.get(key), right.cells.get(key));
      if (diff !== undefined) differences.push({ where: `${name}!${key}`, detail: diff });
    }
  }
  return differences;
}

/**
 * Describes how two cells differ, or `undefined` when they match.
 *
 * @param left Expected cell.
 * @param right Actual cell.
 * @returns A one-line detail, or `undefined`.
 */
function cellDifference(left: CellModel | undefined, right: CellModel | undefined): string | undefined {
  if (left === undefined && right === undefined) return undefined;
  if (left === undefined) return `missing → ${describe(right)}`;
  if (right === undefined) return `${describe(left)} → missing`;
  if (left.t !== right.t) return `type ${left.t} → ${right.t}`;

  if (left.t === 'n') {
    const a = Number(left.v);
    const b = Number(right.v);
    if (Number.isNaN(a) && Number.isNaN(b)) return undefined;
    if (!nearlyEqual(a, b)) return `number ${String(left.v)} → ${String(right.v)}`;
    return undefined;
  }

  if (left.t === 'e') {
    if (String(left.v) !== String(right.v)) return `error ${String(left.v)} → ${String(right.v)}`;
    return undefined;
  }

  if (left.t === 'b') {
    if (Boolean(left.v) !== Boolean(right.v)) return `bool ${String(left.v)} → ${String(right.v)}`;
    return undefined;
  }

  if (String(left.v ?? '') !== String(right.v ?? '')) {
    return `value ${JSON.stringify(left.v)} → ${JSON.stringify(right.v)}`;
  }
  return undefined;
}

/**
 * @param a Left float.
 * @param b Right float.
 * @returns Whether they match within {@link FLOAT_TOLERANCE}.
 */
function nearlyEqual(a: number, b: number): boolean {
  if (a === b) return true;
  if (!Number.isFinite(a) || !Number.isFinite(b)) return false;
  const scale = Math.max(1, Math.abs(a), Math.abs(b));
  return Math.abs(a - b) <= FLOAT_TOLERANCE * scale;
}

/**
 * @param cell Cell to summarise.
 * @returns Short debug text.
 */
function describe(cell: CellModel | undefined): string {
  if (cell === undefined) return 'missing';
  return `${cell.t} ${JSON.stringify(cell.v)}`;
}
