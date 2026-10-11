/**
 * `@cellforge/engine` — the calculation port and its worker protocol.
 *
 * Phase 1 wires the Univer formula engine behind this port from the renderer;
 * the headless Node implementation used by the differential harness against
 * Excel lands with the compatibility phase.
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
