/**
 * A calculation port that computes, in plain JavaScript.
 *
 * It evaluates the formulas of a workbook model — including the dynamic array
 * functions `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `SEQUENCE`, `XLOOKUP`, `LET` and
 * `LAMBDA` and the way their results spill — without Univer, a DOM, or a worker.
 * It is what lets a test, a script or a worker ask "what does this workbook
 * compute?" and see the spill, which the grid's engine only reports through its own
 * worksheet.
 *
 * It is not a complete formula engine: see `docs/COMPATIBILITY.md` for the list of
 * functions it knows. A function it does not know gives `#NAME?`, never a guess.
 */

import { toCellKey, type CellModel, type WorkbookModel } from '@cellforge/model';

import { WorkbookCalculator, applyCalculation, type Calculation } from './formula/calculator.js';
import type { ComputedCell, EngineChange, EvaluateRequest, IEnginePort, RecalcResult } from './ports.js';

/** Whether a stored cell already says what a computed one does. */
function agrees(cell: CellModel | undefined, computed: ComputedCell, anchorOf?: string): boolean {
  if (cell === undefined) return false;
  if (cell.t !== computed.type && !(cell.t === 'd' && computed.type === 'n')) return false;
  if (cell.v !== computed.value) return false;
  if (computed.spill !== undefined && (cell.D !== true || cell.F !== computed.spill)) return false;
  if (computed.spill === undefined && cell.D === true && cell.F !== computed.key) return false;
  return anchorOf === undefined || cell.f === undefined;
}

/**
 * An {@link IEnginePort} over a workbook model.
 */
export class FormulaEngine implements IEnginePort {
  #workbook: WorkbookModel | undefined;
  #disposed = false;

  /**
   * @param workbook Workbook to calculate; it is read, and written only by {@link apply}.
   */
  constructor(workbook?: WorkbookModel) {
    this.#workbook = workbook;
  }

  /**
   * Replaces the workbook the engine calculates.
   *
   * @param workbook Workbook to calculate from now on.
   */
  load(workbook: WorkbookModel): void {
    this.#assertOpen();
    this.#workbook = workbook;
  }

  /**
   * Calculates the whole workbook without changing it.
   *
   * @returns The computed cells, including every spill.
   */
  calculate(): Calculation {
    return new WorkbookCalculator(this.#loaded()).calculate();
  }

  /**
   * Calculates the workbook and writes the results into it: values, the `D` flag
   * and spill range of dynamic arrays, and the cells they filled.
   *
   * @returns The calculation that was applied.
   */
  apply(): Calculation {
    const calculation = this.calculate();
    applyCalculation(this.#loaded(), calculation);
    return calculation;
  }

  /**
   * Recomputes the workbook.
   *
   * The whole workbook is recalculated, since a spill can change what a distant
   * formula reads; what is returned is what differs from the model, plus the cells
   * that were edited.
   *
   * @param changes Edited cells.
   * @returns The cells whose computed value changed.
   */
  async recalc(changes: readonly EngineChange[]): Promise<RecalcResult> {
    this.#assertOpen();
    const started = performance.now();
    const workbook = this.#loaded();
    const calculation = this.calculate();

    const edited = new Set(changes.map((change) => `${change.sheetId}\u0000${toCellKey(change.ref)}`));
    const computed: ComputedCell[] = [];
    for (const [sheetId, cells] of calculation.cells) {
      const sheet = workbook.sheets.find((candidate) => candidate.id === sheetId);
      for (const [key, cell] of cells) {
        const stored = sheet?.cells.get(key);
        const wasEdited = edited.has(`${sheetId}\u0000${key}`);
        if (!wasEdited && agrees(stored, cell, cell.spilledFrom)) continue;
        computed.push(cell);
      }
    }
    for (const [sheetId, keys] of calculation.released) {
      const sheet = workbook.sheets.find((candidate) => candidate.id === sheetId);
      const sheetComputed = calculation.cells.get(sheetId);
      for (const key of keys) {
        if (sheetComputed?.has(key)) continue;
        const stored = sheet?.cells.get(key);
        if (stored !== undefined && stored.f !== undefined) continue;
        const wasEdited = edited.has(`${sheetId}\u0000${key}`);
        if (!wasEdited && (stored === undefined || (stored.t === 'z' && stored.v === undefined))) continue;
        computed.push({ sheetId, key, type: 'z', display: '' });
      }
    }
    return {
      computed,
      failures: calculation.failures.map((failure) => ({ ...failure })),
      durationMs: performance.now() - started,
    };
  }

  /**
   * Evaluates a formula without storing it.
   *
   * @param request Formula and the cell it is typed into.
   * @returns The value, with the range it would spill into when it is an array.
   * @throws FormulaSyntaxError when the formula does not parse — the formula bar
   *   shows that before the edit is committed.
   */
  async evaluate(request: EvaluateRequest): Promise<ComputedCell | undefined> {
    this.#assertOpen();
    return new WorkbookCalculator(this.#loaded()).evaluate(request.sheetId, request.formula, request.at);
  }

  /** Whether {@link dispose} has been called on this engine. */
  get disposed(): boolean {
    return this.#disposed;
  }

  /** Releases the workbook; further calls throw. */
  dispose(): void {
    this.#disposed = true;
    this.#workbook = undefined;
  }

  #loaded(): WorkbookModel {
    this.#assertOpen();
    if (this.#workbook === undefined) throw new Error('FormulaEngine has no workbook: call load() first');
    return this.#workbook;
  }

  #assertOpen(): void {
    if (this.#disposed) throw new Error('FormulaEngine is disposed');
  }
}

/**
 * Builds a {@link FormulaEngine}.
 *
 * @param workbook Optional workbook to calculate.
 * @returns A fresh port instance.
 */
export function createFormulaEngine(workbook?: WorkbookModel): FormulaEngine {
  return new FormulaEngine(workbook);
}
