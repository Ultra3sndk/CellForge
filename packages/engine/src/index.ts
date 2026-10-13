/**
 * `@cellforge/engine` — the calculation port and its worker protocol.
 *
 * The desktop renderer still computes through Univer in-process. This package
 * owns the port contract, the worker message shapes, a {@link NullEngine}
 * stand-in, a {@link CachedEngine} for known answers in Node tests, and an
 * in-process {@link dispatchEngineRequest} bridge so the worker protocol can be
 * exercised without a separate process. A headless formula implementation lands
 * with the compatibility phase.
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

export {
  CachedEngine,
  createCachedEngine,
  type CachedCellTable,
  type CachedCellValue,
} from './cached-engine.js';

export { dispatchEngineRequest } from './worker-bridge.js';
