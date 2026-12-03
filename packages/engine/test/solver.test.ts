/**
 * Solver: the simplex, the nonlinear search, and the workbook front end.
 */

import { createEmptyWorkbook, setCell, setCellValue, setFormula } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import {
  applyCalculation,
  calculateWorkbook,
  expandReference,
  solveLinearProgram,
  solveNonlinear,
  solveWorkbook,
  type CellAddress,
} from '@cellforge/engine';

describe('solveLinearProgram', () => {
  it('maximizes a small production problem', () => {
    const result = solveLinearProgram({
      sense: 'max',
      c: [3, 2],
      constraints: [
        { a: [1, 1], op: '<=', b: 4 },
        { a: [1, 3], op: '<=', b: 6 },
        { a: [1, 0], op: '<=', b: 3 },
      ],
    });
    expect(result.status).toBe('optimal');
    expect(result.x[0]).toBeCloseTo(3, 9);
    expect(result.x[1]).toBeCloseTo(1, 9);
    expect(result.objective).toBeCloseTo(11, 9);
  });

  it('minimizes with >= and = rows (phase 1)', () => {
    // min 2x + 3y  s.t.  x + y >= 4,  x + 3y >= 6,  x - y = 0 → x = y = 3 ... check: x+y=6 ok
    const result = solveLinearProgram({
      sense: 'min',
      c: [2, 3],
      constraints: [
        { a: [1, 1], op: '>=', b: 4 },
        { a: [1, 3], op: '>=', b: 6 },
        { a: [1, -1], op: '=', b: 0 },
      ],
    });
    expect(result.status).toBe('optimal');
    expect(result.x[0]).toBeCloseTo(2, 9);
    expect(result.x[1]).toBeCloseTo(2, 9);
    expect(result.objective).toBeCloseTo(10, 9);
  });

  it('handles bounds, free variables and a constant', () => {
    const result = solveLinearProgram({
      sense: 'min',
      c: [1, 1],
      constant: 100,
      constraints: [{ a: [1, 1], op: '>=', b: -5 }],
      lower: [Number.NEGATIVE_INFINITY, -3],
      upper: [10, Number.POSITIVE_INFINITY],
    });
    expect(result.status).toBe('optimal');
    expect(result.objective).toBeCloseTo(95, 9);
    expect(result.x[0]! + result.x[1]!).toBeCloseTo(-5, 9);
  });

  it('detects infeasible and unbounded programs', () => {
    expect(
      solveLinearProgram({ sense: 'max', c: [1], constraints: [{ a: [1], op: '>=', b: 5 }, { a: [1], op: '<=', b: 3 }] }).status,
    ).toBe('infeasible');
    expect(solveLinearProgram({ sense: 'max', c: [1, 1], constraints: [{ a: [1, -1], op: '<=', b: 1 }] }).status).toBe('unbounded');
    expect(solveLinearProgram({ sense: 'max', c: [1], constraints: [], lower: [5], upper: [3] }).status).toBe('infeasible');
  });

  it('survives a degenerate vertex without cycling', () => {
    // Beale's classic cycling example; Bland's rule terminates.
    const result = solveLinearProgram({
      sense: 'min',
      c: [-0.75, 150, -0.02, 6],
      constraints: [
        { a: [0.25, -60, -0.04, 9], op: '<=', b: 0 },
        { a: [0.5, -90, -0.02, 3], op: '<=', b: 0 },
        { a: [0, 0, 1, 0], op: '<=', b: 1 },
      ],
    });
    expect(result.status).toBe('optimal');
    expect(result.objective).toBeCloseTo(-0.05, 9);
  });

  it('copes with a redundant equality', () => {
    const result = solveLinearProgram({
      sense: 'max',
      c: [1, 1],
      constraints: [
        { a: [1, 1], op: '=', b: 4 },
        { a: [2, 2], op: '=', b: 8 },
        { a: [1, 0], op: '<=', b: 3 },
      ],
    });
    expect(result.status).toBe('optimal');
    expect(result.objective).toBeCloseTo(4, 9);
  });

  it('solves integer programs by branch and bound', () => {
    // The relaxation peaks at (3, 1.5) = 21; the integer optimum is (4, 0) = 20.
    const problem = {
      sense: 'max' as const,
      c: [5, 4],
      constraints: [
        { a: [6, 4], op: '<=' as const, b: 24 },
        { a: [1, 2], op: '<=' as const, b: 6 },
      ],
    };
    expect(solveLinearProgram(problem).objective).toBeCloseTo(21, 9);
    const integer = solveLinearProgram({ ...problem, integer: [true, true] });
    expect(integer.status).toBe('optimal');
    expect(integer.x).toEqual([4, 0]);
    expect(integer.objective).toBe(20);
    expect(integer.nodes).toBeGreaterThan(1);
  });

  it('reports an integer program with no integer point', () => {
    const result = solveLinearProgram({
      sense: 'max',
      c: [1],
      constraints: [{ a: [2], op: '=', b: 3 }],
      integer: [true],
    });
    expect(result.status).toBe('infeasible');
  });

  it('solves a knapsack with binary variables', () => {
    const values = [10, 13, 7, 8];
    const weights = [5, 7, 4, 3];
    const result = solveLinearProgram({
      sense: 'max',
      c: values,
      constraints: [{ a: weights, op: '<=', b: 12 }],
      upper: [1, 1, 1, 1],
      integer: [true, true, true, true],
    });
    expect(result.status).toBe('optimal');
    expect(result.objective).toBe(25); // items 1 and 3 and 4: 10+7+8 = 25 at weight 12
    expect(result.x).toEqual([1, 0, 1, 1]);
  });

  it('rejects non-finite or ragged input', () => {
    expect(() => solveLinearProgram({ sense: 'max', c: [Number.NaN], constraints: [] })).toThrow(RangeError);
    expect(() => solveLinearProgram({ sense: 'max', c: [1], constant: Number.NaN, constraints: [] })).toThrow(RangeError);
    expect(() => solveLinearProgram({ sense: 'max', c: [1], lower: [Number.NaN], constraints: [] })).toThrow(RangeError);
    expect(() => solveLinearProgram({ sense: 'max', c: [1], upper: [Number.NaN], constraints: [] })).toThrow(RangeError);
    expect(() => solveLinearProgram({ sense: 'max', c: [1, 2], constraints: [{ a: [1], op: '<=', b: 1 }] })).toThrow(/one coefficient/);
    expect(solveLinearProgram({ sense: 'max', c: [1], lower: [Number.POSITIVE_INFINITY], constraints: [] }).status).toBe('infeasible');
    expect(solveLinearProgram({ sense: 'max', c: [1], upper: [Number.NEGATIVE_INFINITY], constraints: [] }).status).toBe('infeasible');
  });

  it('does not claim unbounded on an infeasible MIP with an unbounded LP relaxation', () => {
    const result = solveLinearProgram({
      sense: 'max',
      c: [1, 1],
      constraints: [{ a: [1, -1], op: '=', b: 0.5 }],
      integer: [true, true],
    });
    expect(result.status).toBe('infeasible');
  });

  it('re-checks constraints after integer rounding within integerTolerance', () => {
    const result = solveLinearProgram({
      sense: 'max',
      c: [1],
      constraints: [{ a: [1], op: '<=', b: 0.9999995 }],
      integer: [true],
    });
    expect(result.status).toBe('optimal');
    expect(result.x).toEqual([0]);
    expect(result.objective).toBe(0);
  });
});

describe('solveNonlinear', () => {
  it('minimizes a smooth function', () => {
    const result = solveNonlinear({ sense: 'min', f: ([x, y]) => (x! - 3) ** 2 + (y! + 1) ** 2, x0: [0, 0] });
    expect(result.status).toBe('optimal');
    expect(result.x[0]).toBeCloseTo(3, 4);
    expect(result.x[1]).toBeCloseTo(-1, 4);
  });

  it('honours bounds', () => {
    const result = solveNonlinear({ sense: 'min', f: ([x]) => (x! - 5) ** 2, x0: [0], lower: [0], upper: [2] });
    expect(result.x[0]).toBeCloseTo(2, 6);
  });

  it('maximizes under an inequality constraint', () => {
    // max xy  s.t.  x + y <= 10  →  (5, 5)
    const result = solveNonlinear({
      sense: 'max',
      f: ([x, y]) => x! * y!,
      x0: [1, 1],
      lower: [0, 0],
      constraints: [{ g: ([x, y]) => x! + y!, op: '<=', b: 10 }],
    });
    expect(result.status).toBe('optimal');
    expect(result.x[0]).toBeCloseTo(5, 3);
    expect(result.x[1]).toBeCloseTo(5, 3);
    expect(result.objective).toBeCloseTo(25, 3);
    expect(result.violation).toBeLessThan(1e-6);
  });

  it('meets an equality constraint', () => {
    // min x² + y²  s.t.  x + y = 2  →  (1, 1)
    const result = solveNonlinear({
      sense: 'min',
      f: ([x, y]) => x! ** 2 + y! ** 2,
      x0: [3, -1],
      constraints: [{ g: ([x, y]) => x! + y!, op: '=', b: 2 }],
    });
    expect(result.status).toBe('optimal');
    expect(result.x[0]).toBeCloseTo(1, 3);
    expect(result.x[1]).toBeCloseTo(1, 3);
  });

  it('reports contradictory constraints as infeasible', () => {
    const result = solveNonlinear({
      sense: 'min',
      f: ([x]) => x!,
      x0: [0],
      constraints: [
        { g: ([x]) => x!, op: '>=', b: 5 },
        { g: ([x]) => x!, op: '<=', b: 1 },
      ],
    });
    expect(result.status).toBe('infeasible');
    expect(result.violation).toBeGreaterThan(1);
  });

  it('is deterministic and stops at its budget', () => {
    const problem = { sense: 'min' as const, f: ([x, y]: readonly number[]) => Math.sin(x! * 3) + (x! - 1) ** 2 + y! ** 2, x0: [4, 4] };
    expect(solveNonlinear(problem).x).toEqual(solveNonlinear(problem).x);
    const limited = solveNonlinear(problem, { maxEvaluations: 20 });
    expect(limited.status).toBe('evaluation-limit');
    expect(limited.evaluations).toBeLessThanOrEqual(20);
    expect(Number.isFinite(limited.objective)).toBe(true);
  });

  it('rejects contradictory bounds and non-finite objectives as infeasible', () => {
    const badBounds = solveNonlinear({ sense: 'min', f: ([x]) => x!, x0: [0], lower: [5], upper: [2] });
    expect(badBounds.status).toBe('infeasible');
    expect(badBounds.evaluations).toBe(0);

    const alwaysNan = solveNonlinear({ sense: 'min', f: () => Number.NaN, x0: [0], lower: [0], upper: [10] });
    expect(alwaysNan.status).toBe('infeasible');
    expect(Number.isNaN(alwaysNan.objective)).toBe(true);

    const undefConstraint = solveNonlinear({
      sense: 'min',
      f: ([x]) => (x! - 2) ** 2,
      x0: [-1],
      lower: [-5],
      upper: [5],
      constraints: [{ g: ([x]) => (x! < 0 ? Number.NaN : x!), op: '>=', b: 1 }],
    });
    expect(undefConstraint.status).toBe('optimal');
    expect(undefConstraint.x[0]).toBeCloseTo(2, 3);
  });
});

describe('solveWorkbook', () => {
  /** Two products, two resources: the textbook production plan. */
  function plan() {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Plan' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'B1', 0); // table
    setCellValue(sheet, 'C1', 0); // chaise
    setCellValue(sheet, 'B2', 30); // marge table
    setCellValue(sheet, 'C2', 20); // marge chaise
    setCellValue(sheet, 'B3', 4); // bois par table
    setCellValue(sheet, 'C3', 2);
    setCellValue(sheet, 'B4', 2); // travail par table
    setCellValue(sheet, 'C4', 3);
    setFormula(sheet, 'E2', 'SUMPRODUCT(B1:C1,B2:C2)'); // marge
    setFormula(sheet, 'E3', 'SUMPRODUCT(B1:C1,B3:C3)'); // bois utilisé
    setFormula(sheet, 'E4', 'SUMPRODUCT(B1:C1,B4:C4)'); // travail utilisé
    setCellValue(sheet, 'F3', 40);
    setCellValue(sheet, 'F4', 30);
    return { workbook, sheet };
  }

  it('solves a linear model with the simplex and says so', () => {
    const { workbook, sheet } = plan();
    const outcome = solveWorkbook(
      workbook,
      {
        objective: 'E2',
        goal: 'max',
        variables: ['B1:C1'],
        constraints: [
          { cell: 'E3:E4', op: '<=', rhs: 'F3:F4' },
        ],
      },
      { apply: true },
    );
    // 4t + 2c <= 40, 2t + 3c <= 30 → t = 7.5, c = 5, margin 325.
    expect(outcome).toMatchObject({ status: 'optimal', method: 'simplex', linear: true, applied: true });
    expect(outcome.variables.map((entry) => [entry.cell, Number(entry.value.toFixed(6))])).toEqual([
      ['Plan!B1', 7.5],
      ['Plan!C1', 5],
    ]);
    expect(outcome.objective).toBeCloseTo(325, 6);
    expect(outcome.constraints.every((entry) => entry.satisfied && entry.slack === 0)).toBe(true);
    expect(sheet.cells.get('B1')!.v).toBeCloseTo(7.5, 9);
    expect(sheet.cells.get('E2')!.v).toBeCloseTo(325, 6);
  });

  it('does not touch the workbook unless asked', () => {
    const { workbook, sheet } = plan();
    const outcome = solveWorkbook(workbook, { objective: 'E2', goal: 'max', variables: ['B1:C1'], constraints: [{ cell: 'E3:E4', op: '<=', rhs: 'F3:F4' }] });
    expect(outcome.applied).toBe(false);
    expect(sheet.cells.get('B1')!.v).toBe(0);
  });

  it('turns a variable against a constant into a bound, and supports integers', () => {
    const { workbook } = plan();
    const outcome = solveWorkbook(workbook, {
      objective: 'E2',
      goal: 'max',
      variables: ['B1:C1'],
      constraints: [
        { cell: 'E3:E4', op: '<=', rhs: 'F3:F4' },
        { cell: 'B1:C1', op: 'int' },
        { cell: 'B1', op: '<=', rhs: 6 },
      ],
    });
    expect(outcome.status).toBe('optimal');
    const [table, chair] = outcome.variables.map((entry) => entry.value);
    expect(Number.isInteger(table)).toBe(true);
    expect(Number.isInteger(chair)).toBe(true);
    expect(table).toBeLessThanOrEqual(6);
    // 6 tables use 24 wood and 12 labour; chairs: (40-24)/2 = 8 and (30-12)/3 = 6 → 6 chairs. 6*30+6*20 = 300.
    expect(outcome.objective).toBeCloseTo(300, 6);
  });

  it('reaches a value with the simplex when the model is linear', () => {
    const { workbook } = plan();
    const outcome = solveWorkbook(workbook, {
      objective: 'E2',
      goal: 'value',
      value: 150,
      variables: ['B1:C1'],
      constraints: [{ cell: 'E3:E4', op: '<=', rhs: 'F3:F4' }],
    });
    expect(outcome.status).toBe('optimal');
    expect(outcome.objective).toBeCloseTo(150, 6);
  });

  it('reports an impossible model as infeasible, and a free one as unbounded', () => {
    const { workbook } = plan();
    const infeasible = solveWorkbook(workbook, {
      objective: 'E2',
      goal: 'max',
      variables: ['B1:C1'],
      constraints: [{ cell: 'E3', op: '>=', rhs: 100 }, { cell: 'E3', op: '<=', rhs: 40 }],
    });
    expect(infeasible).toMatchObject({ status: 'infeasible', method: 'simplex', objective: Number.NaN });
    const unbounded = solveWorkbook(workbook, { objective: 'E2', goal: 'max', variables: ['B1:C1'] });
    expect(unbounded.status).toBe('unbounded');
  });

  it('switches to the nonlinear search when the model is not linear', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    setCellValue(sheet, 'A2', 1);
    setFormula(sheet, 'B1', 'A1*A2'); // surface
    setFormula(sheet, 'B2', '2*A1+2*A2'); // périmètre
    const outcome = solveWorkbook(workbook, {
      objective: 'B1',
      goal: 'max',
      variables: ['A1:A2'],
      constraints: [{ cell: 'B2', op: '<=', rhs: 40 }],
    });
    expect(outcome).toMatchObject({ status: 'optimal', method: 'nonlinear', linear: false });
    expect(outcome.objective).toBeCloseTo(100, 1);
    expect(outcome.variables[0]!.value).toBeCloseTo(10, 1);
  });

  it('refuses the simplex on a nonlinear model and integers on the nonlinear search', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 2);
    setFormula(sheet, 'B1', 'A1^2');
    expect(solveWorkbook(workbook, { objective: 'B1', goal: 'min', variables: ['A1'], method: 'simplex' }).status).toBe('unsupported');
    const integers = solveWorkbook(workbook, { objective: 'B1', goal: 'min', variables: ['A1'], constraints: [{ cell: 'A1', op: 'int' }] });
    expect(integers).toMatchObject({ status: 'unsupported', method: 'nonlinear' });
  });

  it('lets a variable go negative when asked', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 0);
    setFormula(sheet, 'B1', 'A1+10');
    const bounded = solveWorkbook(workbook, { objective: 'B1', goal: 'min', variables: ['A1'] });
    expect(bounded.objective).toBeCloseTo(10, 9);
    const free = solveWorkbook(workbook, { objective: 'B1', goal: 'min', variables: ['A1'], nonNegative: false, constraints: [{ cell: 'A1', op: '>=', rhs: -4 }] });
    expect(free.objective).toBeCloseTo(6, 9);
  });

  it('rejects malformed models', () => {
    const { workbook } = plan();
    const base = { objective: 'E2', goal: 'max', variables: ['B1:C1'] } as const;
    expect(() => solveWorkbook(workbook, { ...base, variables: [] })).toThrow(/at least one variable/);
    expect(() => solveWorkbook(workbook, { ...base, variables: ['B1', 'B1:C1'] })).toThrow(/twice/);
    expect(() => solveWorkbook(workbook, { ...base, variables: ['E2'] })).toThrow(/holds a formula/);
    expect(() => solveWorkbook(workbook, { ...base, objective: 'E2:E3' })).toThrow(/single cell/);
    expect(() => solveWorkbook(workbook, { ...base, constraints: [{ cell: 'E3', op: '<=' }] })).toThrow(/right-hand side/);
    expect(() => solveWorkbook(workbook, { ...base, constraints: [{ cell: 'E3:E4', op: '<=', rhs: 'F3:F5' }] })).toThrow(/different sizes/);
    expect(() => solveWorkbook(workbook, { ...base, constraints: [{ cell: 'E3', op: 'int' }] })).toThrow(/not a variable/);
    expect(() => solveWorkbook(workbook, { ...base, goal: 'value' })).toThrow(/value to reach/);
  });

  it('intersects multiple bounds on the same variable and rejects contradictions immediately', () => {
    const { workbook, sheet } = plan();
    const tightened = solveWorkbook(workbook, {
      objective: 'E2',
      goal: 'max',
      variables: ['B1:C1'],
      constraints: [
        { cell: 'E3:E4', op: '<=', rhs: 'F3:F4' },
        { cell: 'B1', op: '<=', rhs: 5 },
        { cell: 'B1', op: '<=', rhs: 10 },
      ],
    });
    expect(tightened.status).toBe('optimal');
    expect(tightened.variables[0]!.value).toBeLessThanOrEqual(5 + 1e-6);

    const contradictory = solveWorkbook(
      workbook,
      {
        objective: 'E2',
        goal: 'max',
        variables: ['B1:C1'],
        constraints: [
          { cell: 'B1', op: '=', rhs: 3 },
          { cell: 'B1', op: '=', rhs: 5 },
        ],
      },
      { apply: true },
    );
    expect(contradictory.status).toBe('infeasible');
    expect(contradictory.applied).toBe(false);
    expect(contradictory.calculations).toBe(0);
    expect(sheet.cells.get('B1')?.v).toBe(0);

    const badBin = solveWorkbook(workbook, {
      objective: 'E2',
      goal: 'max',
      variables: ['B1:C1'],
      constraints: [
        { cell: 'B1', op: '>=', rhs: 2 },
        { cell: 'B1', op: 'bin' },
      ],
    });
    expect(badBin.status).toBe('infeasible');
  });

  it('reports actual lhs and rhs values on cell-reference constraints', () => {
    const { workbook } = plan();
    const outcome = solveWorkbook(workbook, {
      objective: 'E2',
      goal: 'max',
      variables: ['B1:C1'],
      constraints: [{ cell: 'E3:E4', op: '<=', rhs: 'F3:F4' }],
    });
    expect(outcome.status).toBe('optimal');
    expect(outcome.constraints[0]).toMatchObject({ lhs: 40, rhs: 40, satisfied: true, slack: 0 });
    expect(outcome.constraints[1]).toMatchObject({ lhs: 30, rhs: 30, satisfied: true, slack: 0 });
  });

  it('detects piecewise threshold nonlinearity (IF > 10) and switches away from simplex', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 0);
    setFormula(sheet, 'B1', 'A1');
    setFormula(sheet, 'C1', 'IF(A1>10,1000,A1)');

    const autoOutcome = solveWorkbook(workbook, {
      objective: 'B1',
      goal: 'max',
      variables: ['A1'],
      constraints: [
        { cell: 'A1', op: '<=', rhs: 20 },
        { cell: 'C1', op: '<=', rhs: 15 },
      ],
    });
    expect(autoOutcome.method).toBe('nonlinear');
    expect(autoOutcome.linear).toBe(false);
    expect(autoOutcome.status).toBe('optimal');
    expect(autoOutcome.variables[0]!.value).toBeLessThanOrEqual(10 + 1e-4);
    expect(autoOutcome.constraints.every((c) => c.satisfied)).toBe(true);

    const simplexOnly = solveWorkbook(workbook, {
      objective: 'B1',
      goal: 'max',
      method: 'simplex',
      variables: ['A1'],
      constraints: [
        { cell: 'A1', op: '<=', rhs: 20 },
        { cell: 'C1', op: '<=', rhs: 15 },
      ],
    });
    expect(simplexOnly.status).toBe('unsupported');
  });

  it('never reports a #DIV/0! objective as optimal, preserves date variable types, and reads released spill cells as 0', () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'S' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 1);
    setFormula(sheet, 'B1', '1/0');
    const divZero = solveWorkbook(workbook, { objective: 'B1', goal: 'min', variables: ['A1'] }, { apply: true });
    expect(divZero.status).toBe('infeasible');
    expect(divZero.applied).toBe(false);

    const dateBook = createEmptyWorkbook({ firstSheetName: 'S' });
    const dateSheet = dateBook.sheets[0]!;
    setCell(dateSheet, 'A1', { t: 'd', v: 45000, z: 'yyyy-mm-dd' });
    setFormula(dateSheet, 'B1', 'A1+10');
    const dateSolved = solveWorkbook(
      dateBook,
      { objective: 'B1', goal: 'value', value: 45025, variables: ['A1'] },
      { apply: true },
    );
    expect(dateSolved.status).toBe('optimal');
    expect(dateSheet.cells.get('A1')?.t).toBe('d');
    expect(dateSheet.cells.get('A1')?.v).toBeCloseTo(45015, 6);

    const spillBook = createEmptyWorkbook({ firstSheetName: 'S' });
    const spillSheet = spillBook.sheets[0]!;
    setCellValue(spillSheet, 'A1', 3);
    setFormula(spillSheet, 'B1', 'SEQUENCE(A1)');
    setFormula(spillSheet, 'C1', 'B3');
    applyCalculation(spillBook, calculateWorkbook(spillBook));
    expect(spillSheet.cells.get('B3')?.v).toBe(3);

    // Changing A1 to 1 releases B3: probe must read B3 as 0 (not stale 3).
    const spillSolved = solveWorkbook(spillBook, {
      objective: 'C1',
      goal: 'min',
      method: 'nonlinear',
      variables: ['A1'],
      constraints: [
        { cell: 'A1', op: '>=', rhs: 1 },
        { cell: 'A1', op: '<=', rhs: 1 },
      ],
    });
    expect(spillSolved.status).toBe('optimal');
    expect(spillSolved.objective).toBe(0);
  });

  it('hardens expandReference and exports CellAddress', () => {
    const { workbook } = plan();
    const cells: CellAddress[] = expandReference(workbook, 'Plan!A1:Plan!B2');
    expect(cells.map((c) => c.key)).toEqual(['A1', 'B1', 'A2', 'B2']);
    expect(() => expandReference(workbook, 'Plan!A1:Other!B2')).toThrow(/Invalid reference/);
    expect(() => expandReference(workbook, "''!A1")).toThrow(/Invalid reference/);
    expect(() => expandReference(workbook, '')).toThrow(/Invalid reference/);
    expect(() => expandReference(workbook, 'A$$1')).toThrow(/Invalid reference/);
  });
});
