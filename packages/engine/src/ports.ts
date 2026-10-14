/**
 * The calculation port.
 *
 * The application never talks to a formula engine directly: it talks to this
 * port. That keeps the engine replaceable, and it is what allows the grid view
 * and the headless test harness to compute the same workbook the same way.
 *
 * The port is asynchronous by design. Whatever implements it today — Univer in
 * the renderer, a worker, or a Node process in tests — recalculation must be
 * allowed to leave the caller's thread without changing this contract.
 */

import type { CellKey, CellRef, CellType } from '@cellforge/model';

/** A cell value as produced by recalculating a formula. */
export interface ComputedCell {
  /** Worksheet owning the cell. */
  sheetId: string;
  key: CellKey;
  type: CellType;
  value?: number | string | boolean;
  /** Text Excel would display, before any number format is applied by the view. */
  display: string;
  /** Formula text without its leading `=`, when the cell holds one. */
  formula?: string;
  /**
   * Range the formula in this cell spilled into, in A1 text (`C1:C3`), including the
   * cell itself. Present on the anchor of a dynamic array result only.
   */
  spill?: string;
  /** Anchor of the spill this cell was filled by, on a cell that holds no formula of its own. */
  spilledFrom?: CellKey;
}

/** One cell that changed and must be recalculated. */
export interface EngineChange {
  sheetId: string;
  ref: CellRef;
}

/** Result of a recalculation pass. */
export interface RecalcResult {
  /** Every cell whose computed value changed, dependency order included. */
  computed: ComputedCell[];
  /** Cells the engine could not compute, with a reason. */
  failures: { sheetId: string; key: CellKey; reason: string }[];
  /** Wall-clock duration of the pass, in milliseconds. */
  durationMs: number;
}

/** A request to evaluate a formula outside of a recalculation pass. */
export interface EvaluateRequest {
  sheetId: string;
  /** Formula text, with or without its leading `=`. */
  formula: string;
  /** Cell the formula is being typed into, so that A1-style references resolve. */
  at?: CellRef;
}

/** The contract every calculation engine implementation satisfies. */
export interface IEnginePort {
  /**
   * Recomputes the workbook after a set of cell edits.
   *
   * @param changes Cells that were edited, in application order.
   * @returns The cells whose computed values changed.
   */
  recalc(changes: readonly EngineChange[]): Promise<RecalcResult>;

  /**
   * Evaluates a single formula without committing it.
   *
   * Used by the formula bar to preview a result and to surface a syntax error
   * before the user commits the edit.
   *
   * @param request Formula and the cell it is typed into.
   * @returns The computed cell, or `undefined` when the formula has no value yet.
   */
  evaluate(request: EvaluateRequest): Promise<ComputedCell | undefined>;

  /** Releases workers and listeners held by the engine. */
  dispose(): void;
}
