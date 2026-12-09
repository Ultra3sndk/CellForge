/**
 * Sandboxed JavaScript automation script runner for CellForge workbooks.
 *
 * Scripts execute against a private clone of {@link WorkbookModel} through a
 * frozen, bounded `cf` workbook API. Dangerous globals (`window`, `document`,
 * `globalThis`, `process`, `fetch`, `eval`, `Function`, `require`) are shadowed
 * and prototype-chain escape tokens are rejected before compilation.
 */

import {
  addSheet,
  applyFlashFill,
  applyStyleToRange,
  cloneWorkbook,
  normalizeRange,
  parseCellKey,
  parseRange,
  setCellValue,
  setFormula,
  sheetByName,
  sortSheetRange,
  toCellKey,
  type SheetModel,
  type WorkbookModel,
} from '@cellforge/model';

import { applyCalculation, calculateWorkbook } from '../formula/calculator.js';

/** Maximum cell mutations one script execution may perform by default. */
export const DEFAULT_SCRIPT_MAX_OPS = 20_000;

/** Maximum log lines captured by one script run. */
export const DEFAULT_SCRIPT_MAX_LOGS = 500;

/** Options controlling {@link runWorkbookScript}. */
export interface RunScriptOptions {
  /** Maximum mutations allowed before aborting. */
  maxOps?: number;
  /** Maximum log lines captured. */
  maxLogs?: number;
  /** Default worksheet name (defaults to active sheet). */
  sheetName?: string;
}

/** Result of executing a workbook automation script. */
export interface ScriptRunResult {
  ok: boolean;
  /** Resulting workbook clone when `ok === true`, or untouched original clone on error. */
  workbook: WorkbookModel;
  /** Messages emitted via `cf.log(...)`. */
  logs: string[];
  /** Number of workbook mutations performed. */
  ops: number;
  /** Wall-clock execution time in milliseconds. */
  durationMs: number;
  /** Error message when `ok === false`. */
  error?: string;
}

/** Static guard blocking obvious prototype-chain / Function-constructor sandbox escapes. */
const FORBIDDEN_PATTERNS: readonly { pattern: RegExp; reason: string }[] = [
  { pattern: /\bconstructor\b/, reason: 'Access to "constructor" is forbidden in automation scripts.' },
  { pattern: /\b__proto__\b/, reason: 'Access to "__proto__" is forbidden in automation scripts.' },
  { pattern: /\bprototype\b/, reason: 'Access to "prototype" is forbidden in automation scripts.' },
  { pattern: /\bimport\s*\(/, reason: 'Dynamic import() is forbidden in automation scripts.' },
  { pattern: /\bReflect\b/, reason: 'Reflect is forbidden in automation scripts.' },
  { pattern: /\bProxy\b/, reason: 'Proxy is forbidden in automation scripts.' },
  { pattern: /\beval\b/, reason: 'eval is forbidden in automation scripts.' },
];

/**
 * Executes a CellForge JavaScript automation script on a private clone of `workbook`.
 *
 * @param workbook Source workbook (never mutated in place).
 * @param code JavaScript body using the `cf` API.
 * @param options Operation/log limits and default sheet.
 * @returns Execution outcome with mutated clone (if successful) and console logs.
 */
export function runWorkbookScript(
  workbook: WorkbookModel,
  code: string,
  options: RunScriptOptions = {},
): ScriptRunResult {
  const started = Date.now();
  const maxOps = Math.max(1, options.maxOps ?? DEFAULT_SCRIPT_MAX_OPS);
  const maxLogs = Math.max(1, options.maxLogs ?? DEFAULT_SCRIPT_MAX_LOGS);
  const logs: string[] = [];
  let ops = 0;

  if (code.trim() === '') {
    return {
      ok: false,
      workbook: cloneWorkbook(workbook),
      logs,
      ops: 0,
      durationMs: Date.now() - started,
      error: 'Script code is empty.',
    };
  }

  for (const guard of FORBIDDEN_PATTERNS) {
    if (guard.pattern.test(code)) {
      return {
        ok: false,
        workbook: cloneWorkbook(workbook),
        logs,
        ops: 0,
        durationMs: Date.now() - started,
        error: guard.reason,
      };
    }
  }

  const copy = cloneWorkbook(workbook);
  const defaultSheetName = options.sheetName ?? copy.sheets[copy.activeSheet]?.name ?? copy.sheets[0]?.name ?? 'Feuil1';

  const countOp = (delta = 1): void => {
    ops += delta;
    if (ops > maxOps) {
      throw new Error(`Script exceeded the maximum operation limit (${String(maxOps)}).`);
    }
  };

  const resolveSheet = (name?: string): SheetModel => {
    const targetName = name ?? defaultSheetName;
    const sheet = sheetByName(copy, targetName);
    if (sheet === undefined) throw new Error(`Unknown sheet "${targetName}".`);
    return sheet;
  };

  const cfApi = Object.freeze({
    sheets(): string[] {
      return copy.sheets.map((s) => s.name);
    },
    activeSheet(): string {
      return copy.sheets[copy.activeSheet]?.name ?? defaultSheetName;
    },
    addSheet(name: string): string {
      countOp();
      const created = addSheet(copy, String(name));
      return created.name;
    },
    getValue(ref: string, sheetName?: string): string | number | boolean | null {
      const sheet = resolveSheet(sheetName);
      const parsed = parseCellKey(String(ref).toUpperCase());
      if (parsed === undefined) throw new Error(`Invalid cell reference "${String(ref)}".`);
      const cell = sheet.cells.get(toCellKey(parsed));
      if (cell === undefined || cell.v === undefined || cell.v === null) return null;
      return cell.v;
    },
    setValue(ref: string, value: string | number | boolean | null, sheetName?: string): void {
      countOp();
      const sheet = resolveSheet(sheetName);
      const key = String(ref).toUpperCase();
      if (parseCellKey(key) === undefined) throw new Error(`Invalid cell reference "${String(ref)}".`);
      if (value === null || value === undefined || value === '') {
        sheet.cells.delete(key);
      } else {
        setCellValue(sheet, key, value);
      }
    },
    setFormula(ref: string, formula: string, sheetName?: string): void {
      countOp();
      const sheet = resolveSheet(sheetName);
      const key = String(ref).toUpperCase();
      if (parseCellKey(key) === undefined) throw new Error(`Invalid cell reference "${String(ref)}".`);
      setFormula(sheet, key, String(formula).replace(/^=/, ''));
    },
    getRange(rangeA1: string, sheetName?: string): (string | number | boolean | null)[][] {
      const sheet = resolveSheet(sheetName);
      const parsed = parseRange(String(rangeA1));
      if (parsed === undefined) throw new Error(`Invalid range "${String(rangeA1)}".`);
      const bounds = normalizeRange(parsed);
      const cells = (bounds.end.row - bounds.start.row + 1) * (bounds.end.col - bounds.start.col + 1);
      if (cells > maxOps) throw new Error(`Range "${String(rangeA1)}" is too large.`);
      const out: (string | number | boolean | null)[][] = [];
      for (let r = bounds.start.row; r <= bounds.end.row; r += 1) {
        const row: (string | number | boolean | null)[] = [];
        for (let c = bounds.start.col; c <= bounds.end.col; c += 1) {
          const cell = sheet.cells.get(toCellKey({ row: r, col: c }));
          row.push(cell?.v === undefined || cell.v === null ? null : cell.v);
        }
        out.push(row);
      }
      return out;
    },
    clearRange(rangeA1: string, sheetName?: string): void {
      const sheet = resolveSheet(sheetName);
      const parsed = parseRange(String(rangeA1));
      if (parsed === undefined) throw new Error(`Invalid range "${String(rangeA1)}".`);
      const bounds = normalizeRange(parsed);
      for (let r = bounds.start.row; r <= bounds.end.row; r += 1) {
        for (let c = bounds.start.col; c <= bounds.end.col; c += 1) {
          countOp();
          sheet.cells.delete(toCellKey({ row: r, col: c }));
        }
      }
    },
    setBold(rangeA1: string, bold = true, sheetName?: string): void {
      countOp();
      const sheet = resolveSheet(sheetName);
      const parsed = parseRange(String(rangeA1));
      if (parsed === undefined) throw new Error(`Invalid range "${String(rangeA1)}".`);
      applyStyleToRange(copy, sheet, parsed, { font: { bold: Boolean(bold) } });
    },
    sortRange(
      rangeA1: string,
      keys: readonly { column: number; order: 'asc' | 'desc' }[],
      hasHeaders = true,
      sheetName?: string,
    ): void {
      countOp();
      const sheet = resolveSheet(sheetName);
      const parsed = parseRange(String(rangeA1));
      if (parsed === undefined) throw new Error(`Invalid range "${String(rangeA1)}".`);
      sortSheetRange(sheet, parsed, {
        hasHeader: hasHeaders,
        keys: keys.map((k) => ({ column: k.column, direction: k.order })),
      });
    },
    flashFill(targetCol: number, startRow: number, endRow: number, sheetName?: string): number {
      const sheet = resolveSheet(sheetName);
      const result = applyFlashFill(sheet, {
        start: { row: startRow, col: targetCol },
        end: { row: endRow, col: targetCol },
      });
      countOp(Math.max(1, result.filledCount));
      return result.filledCount;
    },
    recalculate(): void {
      countOp();
      applyCalculation(copy, calculateWorkbook(copy));
    },
    log(...args: unknown[]): void {
      if (logs.length >= maxLogs) return;
      logs.push(
        args
          .map((item) => (typeof item === 'string' ? item : JSON.stringify(item)))
          .join(' '),
      );
    },
  });

  try {
    // eslint-disable-next-line no-new-func -- intentional sandboxed user script runner with shadowed globals
    const fn = new Function(
      'cf',
      'window',
      'document',
      'globalThis',
      'self',
      'process',
      'fetch',
      'XMLHttpRequest',
      'WebSocket',
      'Function',
      'require',
      'importScripts',
      `"use strict";\n${code}`,
    );
    fn.call(
      undefined,
      cfApi,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
    );
    if (ops > 0) {
      applyCalculation(copy, calculateWorkbook(copy));
    }
    return {
      ok: true,
      workbook: copy,
      logs,
      ops,
      durationMs: Date.now() - started,
    };
  } catch (caught) {
    return {
      ok: false,
      workbook: cloneWorkbook(workbook),
      logs,
      ops,
      durationMs: Date.now() - started,
      error: caught instanceof Error ? caught.message : String(caught),
    };
  }
}
