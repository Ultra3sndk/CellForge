/**
 * Spilling: where a dynamic array lands, what blocks it, what reads it, and how it
 * is written back into the model with `D` and its range in `F`.
 */

import { parseRange, setCell, setCellValue, setFormula } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import {
  FormulaEngine,
  FormulaSyntaxError,
  applyCalculation,
  calculateWorkbook,
  createFormulaEngine,
  dispatchEngineRequest,
} from '@cellforge/engine';

import { compute, fixture, valuesAt } from './formula-helpers.js';

describe('where a spill lands', () => {
  it('records the range on the anchor and the origin on each cell it fills', () => {
    const { calculation, sheet } = compute('SORT(B1:B6)');
    const cells = calculation.cells.get(sheet.id)!;

    expect(cells.get('H1')).toMatchObject({ type: 'n', value: 1, spill: 'H1:H6', formula: 'SORT(B1:B6)' });
    expect(cells.get('H1')?.spilledFrom).toBeUndefined();
    expect(cells.get('H2')).toMatchObject({ type: 'n', value: 2, spilledFrom: 'H1' });
    expect(cells.get('H6')).toMatchObject({ value: 8, spilledFrom: 'H1' });
    expect(cells.get('H7')).toBeUndefined();
    expect(cells.get('H2')?.formula).toBeUndefined();
  });

  it('spills right and down, and records the shape', () => {
    const { calculation, sheet } = compute('SEQUENCE(2,3)');

    expect(calculation.cells.get(sheet.id)?.get('H1')?.spill).toBe('H1:J2');
    expect(valuesAt(calculation, sheet, 'H1')).toEqual([
      [1, 2, 3],
      [4, 5, 6],
    ]);
  });

  it('does not spill a single value', () => {
    const { calculation, sheet } = compute('XLOOKUP("fig",A1:A6,B1:B6)');

    expect(calculation.cells.get(sheet.id)?.get('H1')?.spill).toBeUndefined();
  });

  it('spills text, logicals and errors with their types', () => {
    const { calculation, sheet } = compute('{"a";TRUE;#N/A}');
    const cells = calculation.cells.get(sheet.id)!;

    expect(cells.get('H1')).toMatchObject({ type: 's', value: 'a', display: 'a' });
    expect(cells.get('H2')).toMatchObject({ type: 'b', value: true, display: 'TRUE' });
    expect(cells.get('H3')).toMatchObject({ type: 'e', value: '#N/A', display: '#N/A' });
  });

  it('writes a blank in a result as 0, as a reference to an empty cell does', () => {
    const { rows } = compute('G1:G2');

    expect(rows).toEqual([[0], [0]]);
  });
});

describe('what blocks a spill', () => {
  it('is a constant in the way: #SPILL! on the anchor, nothing filled', () => {
    const { calculation, sheet } = compute('SEQUENCE(3)', (data) => setCellValue(data, 'H2', 'in the way'));
    const cells = calculation.cells.get(sheet.id)!;

    expect(cells.get('H1')).toMatchObject({ type: 'e', value: '#SPILL!', spill: 'H1' });
    expect(cells.has('H3')).toBe(false);
  });

  it('is a formula in the way', () => {
    const { calculation, sheet } = compute('SEQUENCE(3)', (data) => setFormula(data, 'H3', '1+1'));

    expect(calculation.cells.get(sheet.id)?.get('H1')?.value).toBe('#SPILL!');
    expect(calculation.cells.get(sheet.id)?.get('H3')?.value).toBe(2);
  });

  it('is a formula in the way, even one that is itself a spill', () => {
    const { calculation, sheet } = compute('SEQUENCE(3)', (data) => setFormula(data, 'G1', 'SEQUENCE(1,3,10)'));
    const cells = calculation.cells.get(sheet.id)!;

    expect(cells.get('G1')).toMatchObject({ value: '#SPILL!' });
    expect(cells.get('H1')?.spill).toBe('H1:H3');
  });

  it('is an earlier spill, which keeps its room', () => {
    // H1 fills H1:H3 first, in reading order; G2 would fill G2:I2, across H2.
    const { calculation, sheet } = compute('SEQUENCE(3)', (data) => setFormula(data, 'G2', 'SEQUENCE(1,3,10)'));
    const cells = calculation.cells.get(sheet.id)!;

    expect(cells.get('H1')?.spill).toBe('H1:H3');
    expect(cells.get('H2')).toMatchObject({ value: 2, spilledFrom: 'H1' });
    expect(cells.get('G2')).toMatchObject({ type: 'e', value: '#SPILL!' });
  });

  it('is the end of the sheet', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'A1048570', 'SEQUENCE(10)');
    const calculation = calculateWorkbook(workbook);

    expect(calculation.cells.get(sheet.id)?.get('A1048570')?.value).toBe('#SPILL!');
    setFormula(sheet, 'A1048570', 'SEQUENCE(7)');
    expect(calculateWorkbook(workbook).cells.get(sheet.id)?.get('A1048570')?.spill).toBe('A1048570:A1048576');
  });

  it('is not an empty styled cell, nor the stale values of the same spill', () => {
    const styled = compute('SEQUENCE(3)', (data) => setCell(data, 'H2', { t: 'z', s: 1 }));
    expect(styled.calculation.cells.get(styled.sheet.id)?.get('H1')?.spill).toBe('H1:H3');

    const { workbook, sheet } = fixture();
    setCell(sheet, 'H1', { t: 'n', v: 1, f: 'SEQUENCE(3)', F: 'H1:H3', D: true });
    setCell(sheet, 'H2', { t: 'n', v: 777 });
    setCell(sheet, 'H3', { t: 'n', v: 888 });
    expect(valuesAt(calculateWorkbook(workbook), sheet, 'H1')).toEqual([[1], [2], [3]]);
  });
});

describe('what reads a spill', () => {
  it('sees the cells it filled, even when it comes first in reading order', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SEQUENCE(4)');
    setFormula(sheet, 'C1', 'SUM(H1:H4)');
    setFormula(sheet, 'C2', 'H3*10');
    const cells = calculateWorkbook(workbook).cells.get(sheet.id)!;

    expect(cells.get('C1')?.value).toBe(10);
    expect(cells.get('C2')?.value).toBe(30);
  });

  it('sees the cells it filled, when a later formula reads them', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SORT(B1:B6)');
    setFormula(sheet, 'J1', 'H2+H6');

    expect(calculateWorkbook(workbook).cells.get(sheet.id)?.get('J1')?.value).toBe(10);
  });

  it('follows a chain of spills', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SORT(B1:B6)');
    setFormula(sheet, 'J1', 'H1:H6*2');
    setFormula(sheet, 'L1', 'SUM(J1:J6)');
    const cells = calculateWorkbook(workbook).cells.get(sheet.id)!;

    expect(cells.get('J1')?.spill).toBe('J1:J6');
    expect(cells.get('J6')?.value).toBe(16);
    expect(cells.get('L1')?.value).toBe(44);
  });

  it('reads the whole spill with the spill reference', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'J1', 'SUM(H1#)');
    setFormula(sheet, 'H1', 'SEQUENCE(4)');
    setFormula(sheet, 'L1', 'ROWS(H1#)');
    setFormula(sheet, 'L2', 'ROWS(B1#)');
    const cells = calculateWorkbook(workbook).cells.get(sheet.id)!;

    setFormula(sheet, 'L3', 'SUM(ANCHORARRAY(H1))');
    const again = calculateWorkbook(workbook).cells.get(sheet.id)!;

    expect(cells.get('J1')?.value).toBe(10);
    expect(again.get('L3')?.value).toBe(10);
    expect(cells.get('L1')?.value).toBe(4);
    expect(cells.get('L2')?.value).toBe('#REF!');
  });

  it('reads a spill on another sheet', () => {
    const { workbook, sheet } = fixture();
    const other = { ...sheet, id: 'other', name: 'Other sheet', cells: new Map() };
    workbook.sheets.push(other);
    setFormula(other, 'A1', 'SORT(Data!B1:B3)');
    setFormula(sheet, 'J1', "SUM('Other sheet'!A1:A3)");
    const cells = calculateWorkbook(workbook).cells;

    expect(cells.get('other')?.get('A1')?.spill).toBe('A1:A3');
    expect(cells.get(sheet.id)?.get('J1')?.value).toBe(7);
  });

  it('reports a reference to a sheet that is not there', () => {
    expect(compute('Nowhere!A1').rows).toEqual([['#REF!']]);
  });
});

describe('what cannot be calculated', () => {
  it('is a cycle, which is #CALC! on both cells and does not hang', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'A10', 'A11+1');
    setFormula(sheet, 'A11', 'A10+1');
    const cells = calculateWorkbook(workbook).cells.get(sheet.id)!;

    expect(cells.get('A10')?.value).toBe('#CALC!');
    expect(cells.get('A11')?.value).toBe('#CALC!');
  });

  it('is a spill that feeds itself', () => {
    // It reads the very cells it would fill: the answer is a cycle, not a hang or a guess.
    const { calculation, sheet } = compute('SEQUENCE(SUM(H2:H3)+2)');

    expect(calculation.cells.get(sheet.id)?.get('H1')).toMatchObject({ type: 'e', value: '#CALC!' });
  });

  it('is a formula that does not parse, which is reported and shown as #NAME?', () => {
    const { calculation, sheet } = compute('SUM(');

    expect(calculation.cells.get(sheet.id)?.get('H1')).toMatchObject({ type: 'e', value: '#NAME?' });
    expect(calculation.failures).toEqual([{ sheetId: sheet.id, key: 'H1', reason: expect.any(String) as string }]);
  });
});

describe('writing the calculation into the model', () => {
  it('marks the anchor, records the range, and stores the spilled values', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SORT(B1:B6)');
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ t: 'n', v: 1, f: 'SORT(B1:B6)', F: 'H1:H6', D: true });
    expect([2, 3, 3, 5, 8].map((_, index) => sheet.cells.get(`H${index + 2}`)?.v)).toEqual([2, 3, 3, 5, 8]);
    expect(sheet.cells.get('H2')).toEqual({ t: 'n', v: 2 });
    expect(sheet.cells.get('H2')?.f).toBeUndefined();
    expect(sheet.cells.get('H2')?.D).toBeUndefined();
  });

  it('is the same the second time, and the third', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'UNIQUE(A1:A6)');
    applyCalculation(workbook, calculateWorkbook(workbook));
    const once = JSON.stringify([...sheet.cells]);
    applyCalculation(workbook, calculateWorkbook(workbook));
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(JSON.stringify([...sheet.cells])).toBe(once);
  });

  it('keeps a dynamic formula that now gives one value, with its own cell as range', () => {
    const { workbook, sheet } = fixture();
    setCell(sheet, 'H1', { t: 'n', v: 0, f: 'XLOOKUP("fig",A1:A6,B1:B6)', D: true });
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ v: 8, D: true, F: 'H1' });
  });

  it('keeps a plain formula plain', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SUM(B1:B6)');
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ v: 22 });
    expect(sheet.cells.get('H1')?.D).toBeUndefined();
    expect(sheet.cells.get('H1')?.F).toBeUndefined();
  });

  it('records #SPILL! on the anchor, which stays dynamic', () => {
    const { workbook, sheet } = fixture();
    setCellValue(sheet, 'H2', 'x');
    setFormula(sheet, 'H1', 'SEQUENCE(3)');
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ t: 'e', v: '#SPILL!', F: 'H1' });
    expect(sheet.cells.get('H2')).toMatchObject({ t: 's', v: 'x' });
  });

  it('empties the cells of a spill that shrank, and keeps their formats', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SEQUENCE(B1)');
    applyCalculation(workbook, calculateWorkbook(workbook));
    expect(sheet.cells.get('H3')?.v).toBe(3);
    sheet.cells.get('H3')!.z = '0.00';
    setCellValue(sheet, 'B1', 2);
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ F: 'H1:H2', D: true });
    expect(sheet.cells.get('H2')?.v).toBe(2);
    expect(sheet.cells.get('H3')).toEqual({ t: 'z', z: '0.00' });
    expect(sheet.cells.has('H4')).toBe(false);
  });

  it('grows a spill into room that the old one did not use', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SEQUENCE(B2)');
    applyCalculation(workbook, calculateWorkbook(workbook));
    expect(sheet.cells.has('H2')).toBe(false);
    setCellValue(sheet, 'B2', 3);
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ F: 'H1:H3', D: true });
    expect(sheet.cells.get('H3')?.v).toBe(3);
  });

  it('fills the fixed range of a legacy array formula, without marking it dynamic', () => {
    const { workbook, sheet } = fixture();
    setCell(sheet, 'H1', { t: 'n', f: 'B1:B3*2', F: 'H1:H4', v: 0 });
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ v: 6, F: 'H1:H4' });
    expect(sheet.cells.get('H1')?.D).toBeUndefined();
    expect(sheet.cells.get('H3')?.v).toBe(6);
    expect(sheet.cells.get('H4')?.v).toBe('#N/A');
  });

  it('keeps a date format on a result that is a number', () => {
    const { workbook, sheet } = fixture();
    setCell(sheet, 'H1', { t: 'd', v: 1, f: 'B1+1', z: 'yyyy-mm-dd' });
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')).toMatchObject({ t: 'd', v: 4, z: 'yyyy-mm-dd' });
  });

  it('never leaves a value it did not compute', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SORT(B1:B6)');
    applyCalculation(workbook, calculateWorkbook(workbook));
    const range = parseRange(sheet.cells.get('H1')!.F!)!;

    expect(range.end.row - range.start.row + 1).toBe(6);
    expect(sheet.cells.get('B1')?.v).toBe(3);
  });
});

describe('the engine as a calculation port', () => {
  it('gives the cells that differ from the model, then nothing once the model agrees', async () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SORT(B1:B6)');
    const engine = createFormulaEngine(workbook);

    const first = await engine.recalc([{ sheetId: sheet.id, ref: { row: 0, col: 7 } }]);
    expect(first.computed.map((cell) => cell.key)).toEqual(['H1', 'H2', 'H3', 'H4', 'H5', 'H6']);
    expect(first.failures).toEqual([]);

    engine.apply();
    const second = await engine.recalc([]);
    expect(second.computed).toEqual([]);

    setCellValue(sheet, 'B6', 0);
    const third = await engine.recalc([]);
    // H4 and H6 hold what they held, and are not reported.
    expect(third.computed.map((cell) => [cell.key, cell.value])).toEqual([
      ['H1', 0],
      ['H2', 1],
      ['H3', 2],
      ['H5', 3],
    ]);
  });

  it('reports the edited cell even when its value did not change', async () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SUM(B1:B6)');
    const engine = createFormulaEngine(workbook);
    engine.apply();

    const result = await engine.recalc([{ sheetId: sheet.id, ref: { row: 0, col: 7 } }]);
    expect(result.computed.map((cell) => cell.key)).toEqual(['H1']);
  });

  it('previews a formula with the range it would spill into', async () => {
    const { workbook, sheet } = fixture();
    const engine = createFormulaEngine(workbook);

    const preview = await engine.evaluate({ sheetId: sheet.id, formula: '=SORT(B1:B6)', at: { row: 2, col: 4 } });
    expect(preview).toMatchObject({ key: 'E3', value: 1, spill: 'E3:E8', formula: 'SORT(B1:B6)' });

    const single = await engine.evaluate({ sheetId: sheet.id, formula: 'SUM(B1:B6)' });
    expect(single).toMatchObject({ key: 'A1', value: 22 });
    expect(single?.spill).toBeUndefined();

    const lambda = await engine.evaluate({ sheetId: sheet.id, formula: 'LAMBDA(x,x)' });
    expect(lambda).toMatchObject({ type: 'e', value: '#CALC!' });
  });

  it('refuses a formula that does not parse, so the formula bar can say so', async () => {
    const { workbook, sheet } = fixture();
    const engine = createFormulaEngine(workbook);

    await expect(engine.evaluate({ sheetId: sheet.id, formula: 'SUM(' })).rejects.toBeInstanceOf(FormulaSyntaxError);
    await expect(engine.evaluate({ sheetId: 'missing', formula: '1' })).rejects.toThrow(/Unknown worksheet/);
  });

  it('answers through the worker protocol', async () => {
    const { workbook, sheet } = fixture();
    const engine = createFormulaEngine(workbook);

    const ok = await dispatchEngineRequest(engine, {
      kind: 'evaluate',
      requestId: 1,
      request: { sheetId: sheet.id, formula: 'SEQUENCE(3)' },
    });
    expect(ok).toMatchObject({ kind: 'evaluated', cell: { value: 1, spill: 'A1:A3' } });

    const bad = await dispatchEngineRequest(engine, {
      kind: 'evaluate',
      requestId: 2,
      request: { sheetId: sheet.id, formula: '1+' },
    });
    expect(bad).toMatchObject({ kind: 'failed', requestId: 2 });
  });

  it('needs a workbook, and stops once disposed', async () => {
    const empty = new FormulaEngine();
    await expect(empty.recalc([])).rejects.toThrow(/no workbook/);

    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SUM(B1:B6)');
    empty.load(workbook);
    const loaded = await empty.recalc([]);
    expect(loaded.computed.find((c) => c.key === 'H1')?.value).toBe(22);

    const engine = createFormulaEngine(workbook);
    engine.dispose();
    expect(() => engine.calculate()).toThrow(/disposed/);
    await expect(engine.evaluate({ sheetId: 'x', formula: '1' })).rejects.toThrow(/disposed/);
  });

  it('handles A1# on 1x1 dynamic results, errors, cycles, and multi-cell ranges', () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'FILTER(B1:B6,B1:B6=8)');
    setFormula(sheet, 'J1', 'SUM(H1#)');
    setFormula(sheet, 'J2', 'ROWS(H1#)');
    setFormula(sheet, 'J3', 'SUM(H1:H2#)');

    setCellValue(sheet, 'L2', 'blocker');
    setFormula(sheet, 'L1', 'SEQUENCE(3)');
    setFormula(sheet, 'M1', 'SUM(L1#)');

    setFormula(sheet, 'N1', '1/0');
    setFormula(sheet, 'O1', 'N1#');

    setFormula(sheet, 'P1', 'SUM(P1#)');

    const cells = calculateWorkbook(workbook).cells.get(sheet.id)!;
    expect(cells.get('J1')?.value).toBe(8);
    expect(cells.get('J2')?.value).toBe(1);
    expect(cells.get('J3')?.value).toBe('#VALUE!');
    expect(cells.get('M1')?.value).toBe('#SPILL!');
    expect(cells.get('O1')?.value).toBe('#DIV/0!');
    expect(cells.get('P1')?.value).toBe('#CALC!');
  });

  it('reads unquoted accented sheet names and evaluates @ implicit intersection at cell row', () => {
    const { workbook, sheet } = fixture();
    const other = { ...sheet, id: 's-accent', name: 'Données', cells: new Map() };
    setCellValue(other, 'A1', 42);
    workbook.sheets.push(other);
    setFormula(sheet, 'H1', 'Données!A1');
    setFormula(sheet, 'H4', '@B1:B6');

    const cells = calculateWorkbook(workbook).cells.get(sheet.id)!;
    expect(cells.get('H1')?.value).toBe(42);
    expect(cells.get('H4')?.value).toBe(8);
  });

  it('bounds legacy CSE ranges, broadcasts scalars/vectors across CSE F, and bounds evaluate() preview spills', async () => {
    const { workbook, sheet } = fixture();
    setCell(sheet, 'H1', { t: 'n', f: '5', F: 'H1:H4', v: 0 });
    setCell(sheet, 'I1', { t: 'n', f: 'D1:E1', F: 'I1:J3', v: 0 });
    setCell(sheet, 'K1', { t: 'n', f: '1', F: 'A1:XFD1048576', v: 0 });
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect([1, 2, 3, 4].map((r) => sheet.cells.get(`H${r}`)?.v)).toEqual([5, 5, 5, 5]);
    expect(sheet.cells.get('I3')?.v).toBe(1);
    expect(sheet.cells.get('J3')?.v).toBe(2);
    expect(sheet.cells.get('K1')?.v).toBe('#NUM!');

    const engine = createFormulaEngine(workbook);
    const preview = await engine.evaluate({
      sheetId: sheet.id,
      formula: 'SEQUENCE(10)',
      at: { row: 1_048_570, col: 0 },
    });
    expect(preview).toMatchObject({ type: 'e', value: '#SPILL!', spill: 'A1048571' });
  });

  it('avoids false #CALC! when a remembered spill stops spilling and sees a replacement spill on released cells', () => {
    const { workbook, sheet } = fixture();
    setCellValue(sheet, 'C1', 1);
    setFormula(sheet, 'H1', 'IF(C1=1,SEQUENCE(3),H2+1)');
    applyCalculation(workbook, calculateWorkbook(workbook));
    expect(sheet.cells.get('H1')).toMatchObject({ v: 1, F: 'H1:H3', D: true });

    // Now C1=0: H1 stops spilling and reads H2 (which is now released blank), so H1 = 1 (not #CALC!).
    setCellValue(sheet, 'C1', 0);
    const calc1 = calculateWorkbook(workbook);
    expect(calc1.cells.get(sheet.id)?.get('H1')?.value).toBe(1);

    // Another spill G2:I2 claims H2 while earlier cell C2 reads H2: C2 must see the new spill value 11.
    setFormula(sheet, 'C2', 'H2');
    setFormula(sheet, 'G2', 'SEQUENCE(1,3,10)');
    const calc2 = calculateWorkbook(workbook);
    expect(calc2.cells.get(sheet.id)?.get('C2')?.value).toBe(11);
    expect(calc2.cells.get(sheet.id)?.get('H1')?.value).toBe(12);
  });

  it('clears stale formatted w and preserves hyperlinks on spilled and released cells', () => {
    const { workbook, sheet } = fixture();
    setCell(sheet, 'H1', { t: 'n', v: 1, w: 'stale', f: 'SEQUENCE(B1)' });
    setCell(sheet, 'H2', { t: 'z', l: { target: 'https://example.com', tooltip: 'Link 2' } });
    setCell(sheet, 'H3', { t: 'z', l: { target: 'https://example.org' } });
    applyCalculation(workbook, calculateWorkbook(workbook));

    expect(sheet.cells.get('H1')?.w).toBeUndefined();
    expect(sheet.cells.get('H2')?.l).toEqual({ target: 'https://example.com', tooltip: 'Link 2' });
    expect(sheet.cells.get('H3')?.l).toEqual({ target: 'https://example.org' });

    setCellValue(sheet, 'B1', 2);
    applyCalculation(workbook, calculateWorkbook(workbook));
    expect(sheet.cells.get('H3')).toEqual({ t: 'z', l: { target: 'https://example.org' } });
  });

  it('reports released cells and 1x1 spill shrinkage in FormulaEngine.recalc()', async () => {
    const { workbook, sheet } = fixture();
    setFormula(sheet, 'H1', 'SEQUENCE(B1)');
    const engine = createFormulaEngine(workbook);
    engine.apply();
    expect(sheet.cells.get('H1')).toMatchObject({ v: 1, F: 'H1:H3', D: true });

    // Shrink spill to 1x1 while anchor value remains 1!
    setCellValue(sheet, 'B1', 1);
    const shrunk = await engine.recalc([]);
    expect(shrunk.computed.find((c) => c.key === 'H1')).toMatchObject({ key: 'H1', value: 1 });
    expect(shrunk.computed.find((c) => c.key === 'H2')).toMatchObject({ key: 'H2', type: 'z', display: '' });
    expect(shrunk.computed.find((c) => c.key === 'H3')).toMatchObject({ key: 'H3', type: 'z', display: '' });

    engine.apply();
    expect((await engine.recalc([])).computed).toEqual([]);
  });

  it('reports a failure when spill dependencies exceed MAX_PASSES', () => {
    const { workbook, sheet } = fixture();
    sheet.cells.clear();
    setFormula(sheet, 'A1', 'B2');
    setFormula(sheet, 'B1', 'IF(C2>0,SEQUENCE(2),0)');
    setFormula(sheet, 'C1', 'IF(D2>0,SEQUENCE(2),0)');
    setFormula(sheet, 'D1', 'IF(E2>0,SEQUENCE(2),0)');
    setFormula(sheet, 'E1', 'IF(F2>0,SEQUENCE(2),0)');
    setFormula(sheet, 'F1', 'IF(G2>0,SEQUENCE(2),0)');
    setFormula(sheet, 'G1', 'IF(H2>0,SEQUENCE(2),0)');
    setFormula(sheet, 'H1', 'SEQUENCE(2)');

    const calculation = calculateWorkbook(workbook);
    expect(calculation.failures.length).toBeGreaterThan(0);
    expect(calculation.failures[0]?.reason).toMatch(/passes/i);
  });
});
