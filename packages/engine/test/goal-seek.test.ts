/**
 * Goal Seek: the numeric routine, then the workbook command.
 */

import { createEmptyWorkbook, setCellValue, setFormula } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { goalSeek, goalSeekWorkbook } from '@cellforge/engine';

describe('goalSeek', () => {
  it('finds a square root with Newton in a handful of evaluations', () => {
    const result = goalSeek((x) => x * x, { target: 2, guess: 1 });
    expect(result.converged).toBe(true);
    expect(result.method).toBe('newton');
    expect(result.x).toBeCloseTo(Math.SQRT2, 8);
    expect(result.evaluations).toBeLessThan(40);
  });

  it('falls back to bisection where Newton diverges', () => {
    // The cube root's slope is infinite at the root: Newton doubles its error each step.
    const result = goalSeek(Math.cbrt, { target: 0, guess: 1 });
    expect(result.converged).toBe(true);
    expect(Math.abs(result.x)).toBeLessThan(1e-6);
  });

  it('can be told to use bisection only', () => {
    const result = goalSeek((x) => x ** 3 - 8, { target: 0, guess: 0, method: 'bisection' });
    expect(result.method).toBe('bisection');
    expect(result.x).toBeCloseTo(2, 6);
  });

  it('finds a root that is far from the guess', () => {
    const result = goalSeek((x) => 3 * x - 3e6, { target: 0, guess: 0 });
    expect(result.x).toBeCloseTo(1e6, 2);
  });

  it('respects the allowed interval and picks the root inside it', () => {
    const result = goalSeek((x) => x * x, { target: 9, guess: -1, min: -10, max: 0 });
    expect(result.converged).toBe(true);
    expect(result.x).toBeCloseTo(-3, 6);
    const stuck = goalSeek((x) => x * x, { target: 9, guess: 1, min: 0, max: 2 });
    expect(stuck.converged).toBe(false);
    expect(stuck.x).toBeLessThanOrEqual(2);
  });

  it('says so when there is no root, instead of approximating one', () => {
    const result = goalSeek((x) => x * x + 1, { target: 0, guess: 3 });
    expect(result.converged).toBe(false);
    expect(result.reason).toBe('no-root');
    expect(result.error).toBeGreaterThan(0);
  });

  it('reports a function that never gives a number', () => {
    const result = goalSeek(() => Number.NaN, { target: 1, guess: 0 });
    expect(result).toMatchObject({ converged: false, reason: 'invalid-function' });
  });

  it('stops at the evaluation budget', () => {
    const result = goalSeek((x) => x * x * x - 2, { target: 0, guess: 5, method: 'bisection', maxEvaluations: 5 });
    expect(result).toMatchObject({ converged: false, reason: 'max-evaluations' });
    expect(result.evaluations).toBe(5);
  });

  it('accepts a start that already is the answer', () => {
    expect(goalSeek((x) => 2 * x, { target: 10, guess: 5 })).toMatchObject({ converged: true, evaluations: 1 });
  });

  it('validates min, max, and tolerance against NaN and negative values', () => {
    expect(goalSeek((x) => x, { target: 0, guess: 1, min: Number.NaN }).reason).toBe('invalid-function');
    expect(goalSeek((x) => x, { target: 0, guess: 1, max: Number.NaN }).reason).toBe('invalid-function');
    expect(goalSeek((x) => x, { target: 0, guess: 1, tolerance: Number.NaN }).reason).toBe('invalid-function');
    expect(goalSeek((x) => x, { target: 0, guess: 1, tolerance: -1e-6 }).reason).toBe('invalid-function');
  });

  it('reports method bisection when Newton falls back and bisection exhausts maxEvaluations', () => {
    // Flat slope 0 around x=0 makes Newton stop after 3 evaluations, then bisection spends the remaining budget.
    const result = goalSeek((x) => (Math.abs(x) < 1 ? 1 : x - 50), { target: 0, guess: 0, maxEvaluations: 15 });
    expect(result.converged).toBe(false);
    expect(result.reason).toBe('max-evaluations');
    expect(result.method).toBe('bisection');
  });
});

describe('goalSeekWorkbook', () => {
  function loan() {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Prêt' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'B1', 1000); // capital
    setCellValue(sheet, 'B2', 0.05); // taux
    setFormula(sheet, 'B3', 'B1*(1+B2)^3'); // valeur finale
    setFormula(sheet, 'B4', 'B3*2');
    return { workbook, sheet };
  }

  it('finds the changing cell that makes a formula reach a value, without touching the workbook', () => {
    const { workbook, sheet } = loan();
    const result = goalSeekWorkbook(workbook, { target: 'B3', value: 2000, changing: 'B1' });
    expect(result.converged).toBe(true);
    expect(result.x).toBeCloseTo(2000 / 1.05 ** 3, 4);
    expect(result).toMatchObject({ target: "'Prêt'!B3", changing: "'Prêt'!B1", applied: false });
    expect(sheet.cells.get('B1')!.v).toBe(1000);
  });

  it('writes the answer and recalculates the dependants when asked', () => {
    const { workbook, sheet } = loan();
    const result = goalSeekWorkbook(workbook, { target: 'Prêt!B3', value: 2000, changing: '$B$2', min: 0, max: 5, guess: 0.1 }, { apply: true });
    // 1000 * (1 + r)^3 = 2000
    expect(result.x).toBeCloseTo(2 ** (1 / 3) - 1, 6);
    expect(result.applied).toBe(true);
    expect(sheet.cells.get('B2')!.v).toBeCloseTo(2 ** (1 / 3) - 1, 6);
    expect(sheet.cells.get('B3')!.v).toBeCloseTo(2000, 4);
    expect(sheet.cells.get('B4')!.v).toBeCloseTo(4000, 3);
  });

  it('does not write an answer that did not converge', () => {
    const { workbook, sheet } = loan();
    const result = goalSeekWorkbook(workbook, { target: 'B3', value: -5, changing: 'B1', min: 0 }, { apply: true });
    expect(result.converged).toBe(false);
    expect(result.applied).toBe(false);
    expect(sheet.cells.get('B1')!.v).toBe(1000);
  });

  it('refuses a changing cell that holds a formula, and ranges for either cell', () => {
    const { workbook } = loan();
    expect(() => goalSeekWorkbook(workbook, { target: 'B3', value: 1, changing: 'B4' })).toThrow(/not a formula/);
    expect(() => goalSeekWorkbook(workbook, { target: 'B3:B4', value: 1, changing: 'B1' })).toThrow(/single target/);
    expect(() => goalSeekWorkbook(workbook, { target: 'B3', value: 1, changing: 'B1:B2' })).toThrow(/single changing/);
    expect(() => goalSeekWorkbook(workbook, { target: 'Absente!B3', value: 1, changing: 'B1' })).toThrow(/Unknown sheet/);
    expect(() => goalSeekWorkbook(workbook, { target: 'B3', value: 1, changing: 'ZZ' })).toThrow(/Invalid reference/);
  });
});
