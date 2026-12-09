/**
 * Flash Fill (`Cmd/Ctrl+E`): pattern-by-example synthesis over worksheet columns.
 *
 * Pure deterministic synthesizer (zero ML/network/Node) that inspects one or more
 * user-provided example outputs in a target column alongside source columns to
 * its left, identifies the exact transformation rule, and fills remaining rows.
 */

import { normalizeRange, toCellKey, type CellRange } from './address.js';
import type { SheetModel } from './types.js';
import { cellDisplayText, toCellModel } from './values.js';

/** One training pair: input cells from adjacent source columns -> desired output text. */
export interface FlashFillExample {
  inputs: readonly string[];
  output: string;
}

type Transform = (inputs: readonly string[]) => string;

function toTitleCase(text: string): string {
  return text
    .toLocaleLowerCase()
    .replace(/(^|[\s\-_/])(\p{L})/gu, (_m, sep: string, ch: string) => `${sep}${ch.toLocaleUpperCase()}`);
}

function initialsOf(text: string, sep: string): string {
  const words = text
    .trim()
    .split(/[\s\-_]+/)
    .filter((w) => w.length > 0);
  if (words.length === 0) return '';
  const letters = words.map((w) => w[0]!.toLocaleUpperCase());
  return sep === '.' ? `${letters.join('.')}.` : letters.join(sep);
}

function longestCommonPrefix(values: readonly string[]): string {
  if (values.length === 0) return '';
  let prefix = values[0]!;
  for (let i = 1; i < values.length; i += 1) {
    const v = values[i]!;
    let k = 0;
    while (k < prefix.length && k < v.length && prefix[k] === v[k]) k += 1;
    prefix = prefix.slice(0, k);
  }
  return prefix;
}

function longestCommonSuffix(values: readonly string[]): string {
  if (values.length === 0) return '';
  let suffix = values[0]!;
  for (let i = 1; i < values.length; i += 1) {
    const v = values[i]!;
    let k = 0;
    while (k < suffix.length && k < v.length && suffix[suffix.length - 1 - k] === v[v.length - 1 - k]) k += 1;
    suffix = suffix.slice(suffix.length - k);
  }
  return suffix;
}

function matchesAll(examples: readonly FlashFillExample[], fn: Transform): boolean {
  return examples.every((ex) => fn(ex.inputs) === ex.output);
}

function generateCandidates(examples: readonly FlashFillExample[]): Transform[] {
  if (examples.length === 0) return [];
  const colCount = examples[0]!.inputs.length;
  const first = examples[0]!;
  const candidates: Transform[] = [];

  // 1. Single-column case, trim, initials, digits, split, left/right, prefix/suffix
  for (let col = 0; col < colCount; col += 1) {
    const baseTransforms: Transform[] = [
      (inp) => (inp[col] ?? '').trim(),
      (inp) => (inp[col] ?? '').toLocaleUpperCase(),
      (inp) => (inp[col] ?? '').toLocaleLowerCase(),
      (inp) => toTitleCase(inp[col] ?? ''),
      (inp) => initialsOf(inp[col] ?? '', ''),
      (inp) => initialsOf(inp[col] ?? '', '.'),
      (inp) => ((inp[col] ?? '').match(/\d+/g) ?? []).join(''),
      (inp) => ((inp[col] ?? '').match(/\d+/g) ?? [''])[0]!,
      (inp) => {
        const m = (inp[col] ?? '').match(/\d+/g);
        return m === null || m.length === 0 ? '' : m[m.length - 1]!;
      },
    ];
    candidates.push(...baseTransforms);

    // Delimiter split on common separators
    const raw0 = first.inputs[col] ?? '';
    for (const delim of [' ', '-', '_', ',', ';', '/', '.', '@', ':']) {
      if (!raw0.includes(delim)) continue;
      const parts = raw0.split(delim);
      for (let idx = 0; idx < parts.length; idx += 1) {
        candidates.push((inp) => (inp[col] ?? '').split(delim)[idx]?.trim() ?? '');
        candidates.push((inp) => ((inp[col] ?? '').split(delim)[idx]?.trim() ?? '').toLocaleUpperCase());
        candidates.push((inp) => ((inp[col] ?? '').split(delim)[idx]?.trim() ?? '').toLocaleLowerCase());
        candidates.push((inp) => toTitleCase((inp[col] ?? '').split(delim)[idx]?.trim() ?? ''));
      }
      // Last token after delimiter
      candidates.push((inp) => {
        const toks = (inp[col] ?? '').split(delim);
        return toks[toks.length - 1]?.trim() ?? '';
      });
    }
  }

  // 2. Two-column combinations (evaluated BEFORE single-column arbitrary affixes so
  //    multi-column joins like "First Last" or "Last, First" win over hardcoding col 2!)
  if (colCount >= 2) {
    const modes: Array<{ apply: (s: string) => string }> = [
      { apply: (s) => s },
      { apply: (s) => s.toLocaleLowerCase() },
      { apply: (s) => s.toLocaleUpperCase() },
      { apply: (s) => toTitleCase(s) },
      { apply: (s) => (s.trim()[0] ?? '').toLocaleLowerCase() },
      { apply: (s) => (s.trim()[0] ?? '').toLocaleUpperCase() },
    ];
    for (let a = 0; a < colCount; a += 1) {
      for (let b = 0; b < colCount; b += 1) {
        if (a === b) continue;
        for (const ma of modes) {
          for (const mb of modes) {
            const va = ma.apply(first.inputs[a] ?? '');
            const vb = mb.apply(first.inputs[b] ?? '');
            if (va === '' || vb === '') continue;
            const posA = first.output.indexOf(va);
            if (posA < 0) continue;
            const posB = first.output.indexOf(vb, posA + va.length);
            if (posB < 0) continue;
            const prefix = first.output.slice(0, posA);
            const sep = first.output.slice(posA + va.length, posB);
            const suffix = first.output.slice(posB + vb.length);
            candidates.push((inp) => `${prefix}${ma.apply(inp[a] ?? '')}${sep}${mb.apply(inp[b] ?? '')}${suffix}`);
          }
        }
      }
    }
  }

  // 3. Single-column prefix + input + suffix wrapper and fixed left/right slices
  for (let col = 0; col < colCount; col += 1) {
    const raw0 = first.inputs[col] ?? '';
    const idx0 = first.output.indexOf(raw0);
    if (raw0 !== '' && idx0 >= 0) {
      const prefix = first.output.slice(0, idx0);
      const suffix = first.output.slice(idx0 + raw0.length);
      candidates.push((inp) => `${prefix}${inp[col] ?? ''}${suffix}`);
    }
    const lower0 = raw0.toLocaleLowerCase();
    const idxLow = first.output.indexOf(lower0);
    if (lower0 !== '' && idxLow >= 0) {
      const prefix = first.output.slice(0, idxLow);
      const suffix = first.output.slice(idxLow + lower0.length);
      candidates.push((inp) => `${prefix}${(inp[col] ?? '').toLocaleLowerCase()}${suffix}`);
    }
    const upper0 = raw0.toLocaleUpperCase();
    const idxUp = first.output.indexOf(upper0);
    if (upper0 !== '' && idxUp >= 0) {
      const prefix = first.output.slice(0, idxUp);
      const suffix = first.output.slice(idxUp + upper0.length);
      candidates.push((inp) => `${prefix}${(inp[col] ?? '').toLocaleUpperCase()}${suffix}`);
    }

    if (first.output.length > 0 && first.output.length < raw0.length) {
      const len = first.output.length;
      if (raw0.startsWith(first.output)) {
        candidates.push((inp) => (inp[col] ?? '').slice(0, len));
      }
      if (raw0.endsWith(first.output)) {
        candidates.push((inp) => (inp[col] ?? '').slice(-len));
      }
    }
  }

  // 3. Common prefix/suffix fallback when multiple examples share literal affixes around col 0
  if (examples.length >= 2 && colCount >= 1) {
    const outputs = examples.map((e) => e.output);
    const lcp = longestCommonPrefix(outputs);
    const lcs = longestCommonSuffix(outputs);
    if (lcp.length > 0 || lcs.length > 0) {
      candidates.push((inp) => `${lcp}${inp[0] ?? ''}${lcs}`);
    }
  }

  return candidates;
}

/**
 * Infers a deterministic Flash Fill transformation from `examples` and applies it to `targets`.
 *
 * @returns Generated strings for each target row, or `undefined` when no rule matches all examples.
 */
export function inferFlashFill(
  examples: readonly FlashFillExample[],
  targets: readonly (readonly string[])[],
): string[] | undefined {
  if (examples.length === 0) return undefined;
  const candidates = generateCandidates(examples);
  for (const fn of candidates) {
    if (matchesAll(examples, fn)) {
      return targets.map((row) => fn(row));
    }
  }
  return undefined;
}

/**
 * Runs Flash Fill on a target column using contiguous non-empty columns immediately to its left.
 *
 * Inspects non-empty example cells in `targetCol` (skipping a header row if row 0 is text and
 * row 1 is the first example), learns the pattern, and populates blank cells in `targetCol`
 * for all rows where source columns have data.
 */
export function applyFlashFill(
  sheet: SheetModel,
  targetRange: CellRange,
): { filledCount: number; targetColumn: number } {
  const norm = normalizeRange(targetRange);
  const targetCol = norm.start.col;
  if (targetCol === 0) return { filledCount: 0, targetColumn: targetCol };

  // Discover contiguous source columns directly to the left of `targetCol`.
  const sourceCols: number[] = [];
  for (let c = targetCol - 1; c >= 0; c -= 1) {
    let hasData = false;
    for (let r = norm.start.row; r <= norm.end.row + 50; r += 1) {
      const cell = sheet.cells.get(toCellKey({ row: r, col: c }));
      if (cell !== undefined && cell.t !== 'z' && cellDisplayText(cell) !== '') {
        hasData = true;
        break;
      }
    }
    if (!hasData) break;
    sourceCols.unshift(c);
  }
  if (sourceCols.length === 0) return { filledCount: 0, targetColumn: targetCol };

  // Find extent of source data rows starting from `norm.start.row` (or row 0 if single-cell selection).
  let startRow = norm.start.row;
  let endRow = norm.end.row;
  if (startRow === endRow) {
    // Expand up & down to contiguous populated source block.
    while (startRow > 0 && rowHasSource(sheet, startRow - 1, sourceCols)) startRow -= 1;
    while (rowHasSource(sheet, endRow + 1, sourceCols)) endRow += 1;
  }

  // Collect examples & blank target rows. If row `startRow` is a header (different from following filled cells),
  // start at `startRow + 1` when there is at least one example below it.
  const collect = (firstRow: number) => {
    const examples: FlashFillExample[] = [];
    const blanks: { row: number; inputs: string[] }[] = [];
    for (let r = firstRow; r <= endRow; r += 1) {
      const inputs = sourceCols.map((c) => {
        const cell = sheet.cells.get(toCellKey({ row: r, col: c }));
        return cell === undefined ? '' : cellDisplayText(cell);
      });
      if (inputs.every((v) => v === '')) continue;
      const outCell = sheet.cells.get(toCellKey({ row: r, col: targetCol }));
      const outText = outCell === undefined || outCell.t === 'z' ? '' : cellDisplayText(outCell);
      if (outText !== '') examples.push({ inputs, output: outText });
      else blanks.push({ row: r, inputs });
    }
    return { examples, blanks };
  };

  let attempt = collect(startRow);
  let inferred =
    attempt.examples.length > 0 && attempt.blanks.length > 0
      ? inferFlashFill(
          attempt.examples,
          attempt.blanks.map((b) => b.inputs),
        )
      : undefined;

  if (inferred === undefined && startRow < endRow) {
    // Retry assuming `startRow` is a header row.
    const withoutHeader = collect(startRow + 1);
    if (withoutHeader.examples.length > 0 && withoutHeader.blanks.length > 0) {
      inferred = inferFlashFill(
        withoutHeader.examples,
        withoutHeader.blanks.map((b) => b.inputs),
      );
      if (inferred !== undefined) attempt = withoutHeader;
    }
  }

  if (inferred === undefined) return { filledCount: 0, targetColumn: targetCol };

  let filledCount = 0;
  attempt.blanks.forEach((blank, idx) => {
    const value = inferred![idx] ?? '';
    if (value === '') return;
    const cell = toCellModel(value);
    if (cell !== undefined) {
      sheet.cells.set(toCellKey({ row: blank.row, col: targetCol }), cell);
      filledCount += 1;
    }
  });
  return { filledCount, targetColumn: targetCol };
}

function rowHasSource(sheet: SheetModel, row: number, cols: readonly number[]): boolean {
  return cols.some((col) => {
    const cell = sheet.cells.get(toCellKey({ row, col }));
    return cell !== undefined && cell.t !== 'z' && cellDisplayText(cell) !== '';
  });
}
