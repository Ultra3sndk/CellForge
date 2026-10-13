/**
 * Placeholder calculation engine.
 *
 * The desktop renderer still runs Univer's formula engine in-process. This port
 * exists so callers and tests can depend on {@link IEnginePort} without pulling
 * Univer into Node, and so the worker handoff can be wired without inventing a
 * second formula implementation prematurely.
 *
 * `recalc` / `evaluate` return empty results rather than throwing: a missing
 * engine must not look like a formula error inside a cell.
 */

import type {
  ComputedCell,
  EngineChange,
  EvaluateRequest,
  IEnginePort,
  RecalcResult,
} from './ports.js';

/** An `IEnginePort` that performs no calculation. */
export class NullEngine implements IEnginePort {
  /**
   * @param changes Ignored edits.
   * @returns An empty recalculation result with a zero duration.
   */
  async recalc(_changes: readonly EngineChange[]): Promise<RecalcResult> {
    return { computed: [], failures: [], durationMs: 0 };
  }

  /**
   * @param request Ignored formula preview.
   * @returns `undefined` — no value is computed.
   */
  async evaluate(_request: EvaluateRequest): Promise<ComputedCell | undefined> {
    return undefined;
  }

  /** Releases nothing; present to satisfy the port. */
  dispose(): void {}
}

/**
 * Builds a {@link NullEngine}.
 *
 * @returns A fresh port instance.
 */
export function createNullEngine(): IEnginePort {
  return new NullEngine();
}
