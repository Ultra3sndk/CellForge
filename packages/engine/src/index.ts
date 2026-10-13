/**
 * `@cellforge/engine` — the calculation port and its worker protocol.
 *
 * The desktop renderer still computes through Univer in-process. This package
 * owns the port contract, the worker message shapes, and a {@link NullEngine}
 * stand-in so Node tests and future worker wiring share one surface. A headless
 * formula implementation lands with the compatibility phase.
 */

export {
  type ComputedCell,
  type EngineChange,
  type EvaluateRequest,
  type IEnginePort,
  type RecalcResult,
} from './ports.js';

export {
  ENGINE_OUTPUT_TYPES,
  type EngineCell,
  type EngineRequest,
  type EngineResponse,
  type WorkbookHandoff,
} from './worker-protocol.js';

export { NullEngine, createNullEngine } from './null-engine.js';
