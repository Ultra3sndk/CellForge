/**
 * The placeholder calculation port.
 */

import { describe, expect, it } from 'vitest';

import { createNullEngine, ENGINE_OUTPUT_TYPES } from '@cellforge/engine';

describe('NullEngine', () => {
  it('satisfies IEnginePort with empty recalculation results', async () => {
    const engine = createNullEngine();
    const result = await engine.recalc([{ sheetId: 's1', ref: { row: 0, col: 0 } }]);
    expect(result.computed).toEqual([]);
    expect(result.failures).toEqual([]);
    expect(result.durationMs).toBe(0);
    expect(await engine.evaluate({ sheetId: 's1', formula: '=1+1' })).toBeUndefined();
    engine.dispose();
  });

  it('exports the cell types a worker may produce', () => {
    expect(ENGINE_OUTPUT_TYPES).toEqual(['n', 's', 'b', 'e']);
  });
});
