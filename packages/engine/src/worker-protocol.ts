/**
 * Message protocol between the user interface and the calculation worker.
 *
 * Blocks that reach this protocol are structured-clone boundaries: values must
 * stay plain data, and large payloads are transferred rather than copied.
 */

import type { CellType } from '@cellforge/model';

import type { ComputedCell, EngineChange, EvaluateRequest, RecalcResult } from './ports.js';

/** A whole worksheet, as sent to the worker when a workbook is loaded. */
export interface WorkbookHandoff {
  /** Serialized workbook produced by `@cellforge/model`'s snapshot helpers. */
  payload: ArrayBuffer;
}

/** Requests the user interface sends to the worker. */
export type EngineRequest =
  | { readonly kind: 'load'; readonly requestId?: number; readonly workbook: WorkbookHandoff }
  | { readonly kind: 'recalc'; readonly requestId: number; readonly changes: readonly EngineChange[] }
  | { readonly kind: 'evaluate'; readonly requestId: number; readonly request: EvaluateRequest }
  | { readonly kind: 'dispose'; readonly requestId?: number };

/** A cell the worker computed, tagged with the worksheet that owns it. */
export type EngineCell = ComputedCell;

/** Replies the worker sends back. */
export type EngineResponse =
  | { readonly kind: 'loaded'; readonly requestId?: number }
  | {
      readonly kind: 'recalculated';
      readonly requestId: number;
      readonly computed: readonly EngineCell[];
      readonly failures: RecalcResult['failures'];
      readonly durationMs: number;
    }
  | { readonly kind: 'evaluated'; readonly requestId: number; readonly cell: EngineCell | undefined }
  | { readonly kind: 'failed'; readonly requestId: number; readonly reason: string };

/** Cell types an engine is allowed to produce. */
export const ENGINE_OUTPUT_TYPES: readonly CellType[] = ['n', 's', 'b', 'e'];
