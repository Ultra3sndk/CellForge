/**
 * Calculation port that serves values it was given.
 *
 * The desktop renderer still computes through Univer. This engine exists so Node
 * tests and a future worker can exercise {@link IEnginePort} with known answers
 * without pulling Univer into the process — audit C2 follow-up: the port is no
 * longer only a no-op.
 */

import { toCellKey, type CellKey, type CellType } from '@cellforge/model';

import type { ComputedCell, EngineChange, EvaluateRequest, IEnginePort, RecalcResult } from './ports.js';

/** One cached cell the engine may return. */
export interface CachedCellValue {
  type: CellType;
  value?: number | string | boolean;
  display: string;
  formula?: string;
}

/** Map of sheet id → cell key → value. */
export type CachedCellTable = Map<string, Map<CellKey, CachedCellValue>>;

function cloneTable(cells: CachedCellTable): CachedCellTable {
  const copy: CachedCellTable = new Map();
  for (const [sheetId, sheet] of cells) {
    const clonedSheet = new Map<CellKey, CachedCellValue>();
    for (const [key, value] of sheet) {
      clonedSheet.set(key, { ...value });
    }
    copy.set(sheetId, clonedSheet);
  }
  return copy;
}

/**
 * An {@link IEnginePort} that returns pre-loaded cell values and never computes.
 */
export class CachedEngine implements IEnginePort {
  #cells: CachedCellTable;
  #disposed = false;

  /**
   * @param cells Optional initial table; callers may also {@link load}.
   */
  constructor(cells: CachedCellTable = new Map()) {
    this.#cells = cloneTable(cells);
  }

  /**
   * Replaces the cached table.
   *
   * @param cells Values the next recalc / evaluate will serve.
   */
  load(cells: CachedCellTable): void {
    this.#assertOpen();
    this.#cells = cloneTable(cells);
  }

  /**
   * Puts one cell into the cache.
   *
   * @param sheetId Worksheet id.
   * @param key A1 key.
   * @param value Cached value.
   */
  setCell(sheetId: string, key: CellKey, value: CachedCellValue): void {
    this.#assertOpen();
    let sheet = this.#cells.get(sheetId);
    if (sheet === undefined) {
      sheet = new Map();
      this.#cells.set(sheetId, sheet);
    }
    sheet.set(key, { ...value });
  }

  /**
   * @param changes Edited cells; each known cache entry is returned as computed.
   * @returns The cached cells that match the changes, plus a duration.
   */
  async recalc(changes: readonly EngineChange[]): Promise<RecalcResult> {
    this.#assertOpen();
    const started = performance.now();
    const computed: ComputedCell[] = [];
    const failures: RecalcResult['failures'] = [];
    for (const change of changes) {
      const key = toCellKey(change.ref);
      const value = this.#cells.get(change.sheetId)?.get(key);
      if (value === undefined) {
        failures.push({ sheetId: change.sheetId, key, reason: 'not in cache' });
        continue;
      }
      computed.push({
        sheetId: change.sheetId,
        key,
        type: value.type,
        ...(value.value === undefined ? {} : { value: value.value }),
        display: value.display,
        ...(value.formula === undefined ? {} : { formula: value.formula }),
      });
    }
    return { computed, failures, durationMs: performance.now() - started };
  }

  /**
   * Looks up a formula preview by evaluating-cell coordinates when provided.
   *
   * Without `at`, returns `undefined` — this engine does not parse formulas.
   *
   * @param request Formula preview request.
   * @returns The cached cell at `at`, when present.
   */
  async evaluate(request: EvaluateRequest): Promise<ComputedCell | undefined> {
    this.#assertOpen();
    if (request.at === undefined) return undefined;
    const key = toCellKey(request.at);
    const value = this.#cells.get(request.sheetId)?.get(key);
    if (value === undefined) return undefined;
    return {
      sheetId: request.sheetId,
      key,
      type: value.type,
      ...(value.value === undefined ? {} : { value: value.value }),
      display: value.display,
      ...(value.formula === undefined ? {} : { formula: value.formula }),
    };
  }

  /** Whether {@link dispose} has been called on this engine. */
  get disposed(): boolean {
    return this.#disposed;
  }

  /** Marks the engine closed; further calls throw. */
  dispose(): void {
    this.#disposed = true;
    this.#cells = new Map();
  }

  #assertOpen(): void {
    if (this.#disposed) throw new Error('CachedEngine is disposed');
  }
}

/**
 * Builds a {@link CachedEngine}.
 *
 * @param cells Optional initial table.
 * @returns A fresh port instance.
 */
export function createCachedEngine(cells?: CachedCellTable): CachedEngine {
  return new CachedEngine(cells);
}
