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

  it('clones the caller table in constructor and load() so setCell does not mutate it', async () => {
    const sheetMap = new Map([['A1', { type: 'n' as const, value: 1, display: '1' }]]);
    const initial: CachedCellTable = new Map([['s1', sheetMap]]);
    const engine = createCachedEngine(initial);
    engine.setCell('s1', 'B1', { type: 'n', value: 2, display: '2' });
    expect(sheetMap.has('B1')).toBe(false);

    const replacementSheet = new Map([['C1', { type: 's' as const, value: 'ok', display: 'ok' }]]);
    const replacement: CachedCellTable = new Map([['s2', replacementSheet]]);
    engine.load(replacement);
    engine.setCell('s2', 'D1', { type: 'n', value: 9, display: '9' });
    expect(replacementSheet.has('D1')).toBe(false);

    const oldLookup = await engine.recalc([{ sheetId: 's1', ref: { row: 0, col: 0 } }]);
    expect(oldLookup.computed).toEqual([]);
    expect(oldLookup.failures).toEqual([{ sheetId: 's1', key: 'A1', reason: 'not in cache' }]);

    const newLookup = await engine.recalc([{ sheetId: 's2', ref: { row: 0, col: 2 } }]);
    expect(newLookup.computed[0]?.value).toBe('ok');
  });
});

describe('dispatchEngineRequest', () => {
  it('routes load, recalc (including failures), evaluate, and dispose', async () => {
    const engine = new CachedEngine();
    engine.setCell('s1', 'B1', { type: 'n', value: 7, display: '7' });

    expect(await dispatchEngineRequest(engine, { kind: 'load', workbook: { payload: new ArrayBuffer(0) } })).toEqual({
      kind: 'loaded',
    });
    expect(
      await dispatchEngineRequest(engine, { kind: 'load', requestId: 42, workbook: { payload: new ArrayBuffer(0) } }),
    ).toEqual({ kind: 'loaded', requestId: 42 });

    const recalc = await dispatchEngineRequest(engine, {
      kind: 'recalc',
      requestId: 1,
      changes: [
        { sheetId: 's1', ref: { row: 0, col: 1 } },
        { sheetId: 's1', ref: { row: 0, col: 2 } },
      ],
    });
    expect(recalc).toMatchObject({
      kind: 'recalculated',
      requestId: 1,
      failures: [{ sheetId: 's1', key: 'C1', reason: 'not in cache' }],
    });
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

  it('turns a disposed engine into a failed response on recalc, load, and tracked dispose', async () => {
    const engine = createCachedEngine();
    engine.dispose();
    const failed = await dispatchEngineRequest(engine, {
      kind: 'recalc',
      requestId: 9,
      changes: [],
    });
    expect(failed).toEqual({ kind: 'failed', requestId: 9, reason: 'CachedEngine is disposed' });

    const failedLoad = await dispatchEngineRequest(engine, {
      kind: 'load',
      requestId: 10,
      workbook: { payload: new ArrayBuffer(0) },
    });
    expect(failedLoad).toEqual({ kind: 'failed', requestId: 10, reason: 'Engine is disposed' });

    const failedDispose = await dispatchEngineRequest(engine, { kind: 'dispose', requestId: 11 });
    expect(failedDispose).toEqual({ kind: 'failed', requestId: 11, reason: 'Engine is disposed' });
  });
});
