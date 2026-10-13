/**
 * In-process dispatcher for the calculation worker protocol.
 *
 * The real worker process is not wired yet (Univer still runs in the renderer).
 * This bridge lets tests and future worker entrypoints share one routing of
 * {@link EngineRequest} → {@link EngineResponse} against any {@link IEnginePort}.
 */

import type { IEnginePort } from './ports.js';
import type { EngineRequest, EngineResponse } from './worker-protocol.js';

/**
 * Routes one worker request against a port.
 *
 * @param engine Port that performs the work.
 * @param request Message from the UI side.
 * @returns The reply the worker would post back, or `undefined` for `dispose` /
 *   `load` without a payload acknowledgement beyond `loaded`.
 */
export async function dispatchEngineRequest(
  engine: IEnginePort,
  request: EngineRequest,
): Promise<EngineResponse | undefined> {
  switch (request.kind) {
    case 'load':
      // The handoff payload is opaque here: ports that need it implement load
      // themselves (CachedEngine via `load`). A bare IEnginePort is a no-op load.
      return { kind: 'loaded' };
    case 'recalc': {
      try {
        const result = await engine.recalc(request.changes);
        return {
          kind: 'recalculated',
          requestId: request.requestId,
          computed: result.computed,
          durationMs: result.durationMs,
        };
      } catch (error) {
        return {
          kind: 'failed',
          requestId: request.requestId,
          reason: error instanceof Error ? error.message : String(error),
        };
      }
    }
    case 'evaluate': {
      try {
        const cell = await engine.evaluate(request.request);
        return { kind: 'evaluated', requestId: request.requestId, cell };
      } catch (error) {
        return {
          kind: 'failed',
          requestId: request.requestId,
          reason: error instanceof Error ? error.message : String(error),
        };
      }
    }
    case 'dispose':
      engine.dispose();
      return undefined;
  }
}
