/**
 * In-process dispatcher for the calculation worker protocol.
 *
 * The real worker process is not wired yet (Univer still runs in the renderer).
 * This bridge lets tests and future worker entrypoints share one routing of
 * {@link EngineRequest} → {@link EngineResponse} against any {@link IEnginePort}.
 */

import type { IEnginePort } from './ports.js';
import type { EngineRequest, EngineResponse } from './worker-protocol.js';

const disposedPorts = new WeakSet<IEnginePort>();

function isPortDisposed(engine: IEnginePort): boolean {
  return disposedPorts.has(engine) || (engine as { disposed?: unknown }).disposed === true;
}

/**
 * Routes one worker request against a port.
 *
 * @param engine Port that performs the work.
 * @param request Message from the UI side.
 * @returns The reply the worker would post back, or `undefined` for `dispose` on success.
 */
export async function dispatchEngineRequest(
  engine: IEnginePort,
  request: EngineRequest,
): Promise<EngineResponse | undefined> {
  switch (request.kind) {
    case 'load': {
      try {
        if (isPortDisposed(engine)) throw new Error('Engine is disposed');
        // The handoff payload is opaque here: ports that need it implement load
        // themselves (CachedEngine via `load`). A bare IEnginePort is a no-op load.
        return request.requestId === undefined ? { kind: 'loaded' } : { kind: 'loaded', requestId: request.requestId };
      } catch (error) {
        return {
          kind: 'failed',
          requestId: request.requestId ?? 0,
          reason: error instanceof Error ? error.message : String(error),
        };
      }
    }
    case 'recalc': {
      try {
        const result = await engine.recalc(request.changes);
        return {
          kind: 'recalculated',
          requestId: request.requestId,
          computed: result.computed,
          failures: result.failures,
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
    case 'dispose': {
      try {
        if (isPortDisposed(engine)) {
          if (request.requestId !== undefined) {
            return { kind: 'failed', requestId: request.requestId, reason: 'Engine is disposed' };
          }
          return undefined;
        }
        engine.dispose();
        disposedPorts.add(engine);
        return undefined;
      } catch (error) {
        return {
          kind: 'failed',
          requestId: request.requestId ?? 0,
          reason: error instanceof Error ? error.message : String(error),
        };
      }
    }
  }
}
