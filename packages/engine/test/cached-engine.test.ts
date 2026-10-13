/**
 * Cached calculation port and worker-protocol bridge (audit C2).
 */

import { describe, expect, it } from 'vitest';

import {
  createCachedEngine,
  CachedEngine,
  dispatchEngineRequest,
  type CachedCellTable,
} from '@cellforge/engine';

describe('CachedEngine', () => {
  it('returns cached cells on recalc and evaluate', async () => {
    const table: CachedCellTable = new Map([
      [
        's1',
        new Map([
          [
            'A1',
            { type: 'n', value: 42, display: '42', formula: '21*2' },
          ],
        ]),
      ],
    ]);
    const engine = createCachedEngine(table);
    const result = await engine.recalc([{ sheetId: 's1', ref: { row: 0, col: 0 } }]);
    expect(result.computed).toEqual([
      { sheetId: 's1', key: 'A1', type: 'n', value: 42, display: '42', formula: '21*2' },
    ]);
    expect(result.failures).toEqual([]);
    expect(result.durationMs).toBeGreaterThanOrEqual(0);

    const preview = await engine.evaluate({
      sheetId: 's1',
      formula: '=21*2',
      at: { row: 0, col: 0 },
    });
    expect(preview?.display).toBe('42');
  });

  it('names a miss as a failure rather than inventing a value', async () => {
    const engine = createCachedEngine();
    const result = await engine.recalc([{ sheetId: 's1', ref: { row: 1, col: 0 } }]);
    expect(result.computed).toEqual([]);
    expect(result.failures).toEqual([{ sheetId: 's1', key: 'A2', reason: 'not in cache' }]);
  });

  it('refuses use after dispose', async () => {
    const engine = createCachedEngine();
    engine.dispose();
    await expect(engine.recalc([])).rejects.toThrow(/disposed/);
  });
});

describe('dispatchEngineRequest', () => {
  it('routes load, recalc, evaluate, and dispose', async () => {
    const engine = new CachedEngine();
    engine.setCell('s1', 'B1', { type: 'n', value: 7, display: '7' });

    expect(await dispatchEngineRequest(engine, { kind: 'load', workbook: { payload: new ArrayBuffer(0) } })).toEqual({
      kind: 'loaded',
    });

    const recalc = await dispatchEngineRequest(engine, {
      kind: 'recalc',
      requestId: 1,
      changes: [{ sheetId: 's1', ref: { row: 0, col: 1 } }],
    });
    expect(recalc).toMatchObject({ kind: 'recalculated', requestId: 1 });
    expect(recalc && recalc.kind === 'recalculated' ? recalc.computed[0]?.display : undefined).toBe('7');

    const evaluated = await dispatchEngineRequest(engine, {
      kind: 'evaluate',
      requestId: 2,
      request: { sheetId: 's1', formula: '=7', at: { row: 0, col: 1 } },
    });
    expect(evaluated).toMatchObject({ kind: 'evaluated', requestId: 2 });

    expect(await dispatchEngineRequest(engine, { kind: 'dispose' })).toBeUndefined();
    await expect(engine.recalc([])).rejects.toThrow(/disposed/);
  });

  it('turns a disposed engine into a failed response on recalc', async () => {
    const engine = createCachedEngine();
    engine.dispose();
    const failed = await dispatchEngineRequest(engine, {
      kind: 'recalc',
      requestId: 9,
      changes: [],
    });
    expect(failed).toEqual({ kind: 'failed', requestId: 9, reason: 'CachedEngine is disposed' });
  });
});
