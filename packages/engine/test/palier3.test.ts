import { describe, expect, it } from 'vitest';

import {
  createEmptyWorkbook,
  setCellValue,
  setFormula,
} from '@cellforge/model';
import {
  applyCalculation,
  auditCellFormula,
  calculateWorkbook,
  createSolverReportSheet,
  evaluateFormulaSteps,
  loadSolverModelFromWorkbook,
  runWorkbookScript,
  saveSolverModelToWorkbook,
  solveWorkbook,
  traceDependents,
  tracePrecedents,
  type SolverModel,
} from '../src/index.js';

function evalFormula(formula: string, setup?: (sheet: ReturnType<typeof createEmptyWorkbook>['sheets'][0]) => void) {
  const wb = createEmptyWorkbook({ firstSheetName: 'Calc' });
  const sheet = wb.sheets[0]!;
  setup?.(sheet);
  setFormula(sheet, 'Z1', formula);
  const calc = calculateWorkbook(wb);
  applyCalculation(wb, calc);
  return sheet.cells.get('Z1')?.v;
}

describe('Palier 3 — Extended Excel function library', () => {
  it('evaluates lazy IFS, SWITCH, and CHOOSE cleanly', () => {
    expect(evalFormula('IFS(FALSE, 1, TRUE, 42, 1/0, 99)')).toBe(42);
    expect(evalFormula('SWITCH("B", "A", 10, "B", 20, "C", 30, 0)')).toBe(20);
    expect(evalFormula('SWITCH("Z", "A", 10, 99)')).toBe(99);
    expect(evalFormula('CHOOSE(2, 1/0, "picked", 1/0)')).toBe('picked');
  });

  it('evaluates conditional aggregates and statistics', () => {
    const setup = (sheet: ReturnType<typeof createEmptyWorkbook>['sheets'][0]) => {
      setCellValue(sheet, 'A1', 'North');
      setCellValue(sheet, 'B1', 'Pro');
      setCellValue(sheet, 'C1', 100);
      setCellValue(sheet, 'A2', 'North');
      setCellValue(sheet, 'B2', 'Basic');
      setCellValue(sheet, 'C2', 40);
      setCellValue(sheet, 'A3', 'South');
      setCellValue(sheet, 'B3', 'Pro');
      setCellValue(sheet, 'C3', 200);
      setCellValue(sheet, 'A4', 'North');
      setCellValue(sheet, 'B4', 'Pro');
      setCellValue(sheet, 'C4', 160);
    };

    expect(evalFormula('COUNTIF(A1:A4, "North")', setup)).toBe(3);
    expect(evalFormula('COUNTIF(C1:C4, ">=100")', setup)).toBe(3);
    expect(evalFormula('COUNTIFS(A1:A4, "North", B1:B4, "Pro")', setup)).toBe(2);
    expect(evalFormula('SUMIF(A1:A4, "North", C1:C4)', setup)).toBe(300);
    expect(evalFormula('SUMIFS(C1:C4, A1:A4, "North", B1:B4, "Pro")', setup)).toBe(260);
    expect(evalFormula('AVERAGEIF(A1:A4, "North", C1:C4)', setup)).toBe(100);
    expect(evalFormula('AVERAGEIFS(C1:C4, A1:A4, "North", B1:B4, "Pro")', setup)).toBe(130);
    expect(evalFormula('MINIFS(C1:C4, A1:A4, "North")', setup)).toBe(40);
    expect(evalFormula('MAXIFS(C1:C4, A1:A4, "North")', setup)).toBe(160);
    expect(evalFormula('MEDIAN(C1:C4)', setup)).toBe(130);
    expect(evalFormula('LARGE(C1:C4, 2)', setup)).toBe(160);
    expect(evalFormula('SMALL(C1:C4, 2)', setup)).toBe(100);
    expect(evalFormula('RANK.EQ(160, C1:C4)', setup)).toBe(2);
    expect(Number(evalFormula('PERCENTILE.INC(C1:C4, 0.5)', setup))).toBeCloseTo(130, 6);
    expect(Number(evalFormula('STDEV.S(10, 20, 30)'))).toBeCloseTo(10, 6);
    expect(Number(evalFormula('STDEV.P(10, 20, 30)'))).toBeCloseTo(Math.sqrt(200 / 3), 6);
  });

  it('evaluates VLOOKUP, HLOOKUP, MATCH, and dynamic array reshapers', () => {
    const setup = (sheet: ReturnType<typeof createEmptyWorkbook>['sheets'][0]) => {
      setCellValue(sheet, 'A1', 'SKU1');
      setCellValue(sheet, 'B1', 10);
      setCellValue(sheet, 'C1', 'Red');
      setCellValue(sheet, 'A2', 'SKU2');
      setCellValue(sheet, 'B2', 25);
      setCellValue(sheet, 'C2', 'Blue');
      setCellValue(sheet, 'A3', 'SKU3');
      setCellValue(sheet, 'B3', 50);
      setCellValue(sheet, 'C3', 'Green');
    };

    expect(evalFormula('VLOOKUP("SKU2", A1:C3, 3, FALSE)', setup)).toBe('Blue');
    expect(evalFormula('HLOOKUP(10, A1:C3, 2, FALSE)', setup)).toBe(25);
    expect(evalFormula('MATCH("SKU3", A1:A3, 0)', setup)).toBe(3);

    expect(evalFormula('SUM(TAKE(B1:B3, 2))', setup)).toBe(35);
    expect(evalFormula('SUM(DROP(B1:B3, 1))', setup)).toBe(75);
    expect(evalFormula('COUNTA(TOCOL(A1:C3))', setup)).toBe(9);
    expect(evalFormula('COLUMNS(TOROW(A1:B2))', setup)).toBe(4);
    expect(evalFormula('INDEX(CHOOSECOLS(A1:C3, 3, 1), 2, 1)', setup)).toBe('Blue');
    expect(evalFormula('INDEX(CHOOSEROWS(A1:C3, 3, 1), 1, 1)', setup)).toBe('SKU3');
    expect(evalFormula('INDEX(EXPAND(A1:A2, 3, 2, "pad"), 3, 2)', setup)).toBe('pad');
    expect(evalFormula('INDEX(WRAPROWS(SEQUENCE(1, 5), 2, 0), 3, 2)')).toBe(0);
    expect(evalFormula('INDEX(WRAPCOLS(SEQUENCE(5), 2, 0), 2, 3)')).toBe(0);
  });

  it('evaluates math, text, serial date, and financial functions', () => {
    expect(evalFormula('ROUNDUP(3.11, 1)')).toBe(3.2);
    expect(evalFormula('ROUNDDOWN(3.19, 1)')).toBe(3.1);
    expect(evalFormula('CEILING(7, 5)')).toBe(10);
    expect(evalFormula('FLOOR(7, 5)')).toBe(5);
    expect(evalFormula('MROUND(13, 5)')).toBe(15);
    expect(Number(evalFormula('LN(EXP(2))'))).toBeCloseTo(2, 8);
    expect(evalFormula('LOG10(1000)')).toBe(3);
    expect(evalFormula('LOG(8, 2)')).toBe(3);
    expect(evalFormula('PRODUCT(2, 3, 4)')).toBe(24);
    expect(evalFormula('XOR(TRUE, FALSE, FALSE)')).toBe(true);
    expect(evalFormula('XOR(TRUE, TRUE)')).toBe(false);

    expect(evalFormula('LEFT("CellForge", 4)')).toBe('Cell');
    expect(evalFormula('RIGHT("CellForge", 5)')).toBe('Forge');
    expect(evalFormula('MID("CellForge", 5, 5)')).toBe('Forge');
    expect(evalFormula('FIND("F", "CellForge")')).toBe(5);
    expect(evalFormula('SEARCH("forge", "CellForge")')).toBe(5);
    expect(evalFormula('SUBSTITUTE("a-b-c", "-", "/")')).toBe('a/b/c');
    expect(evalFormula('REPLACE("abcdef", 2, 3, "XY")')).toBe('aXYef');
    expect(evalFormula('REPT("ab", 3)')).toBe('ababab');
    expect(evalFormula('PROPER("hello world")')).toBe('Hello World');
    expect(evalFormula('TEXTJOIN(", ", TRUE, "A", "", "B", "C")')).toBe('A, B, C');
    expect(evalFormula('TEXTBEFORE("alice@cellforge.dev", "@")')).toBe('alice');
    expect(evalFormula('TEXTAFTER("alice@cellforge.dev", "@")')).toBe('cellforge.dev');
    expect(evalFormula('INDEX(TEXTSPLIT("a,b;c,d", ",", ";"), 2, 2)')).toBe('d');
    expect(evalFormula('VALUE("1,250.5")')).toBe(1250.5);
    expect(evalFormula('TEXT(0.256, "0.0%")')).toBe('25.6%');

    // Serial dates (no JS Date dependency)
    expect(evalFormula('YEAR(DATE(2026, 12, 9))')).toBe(2026);
    expect(evalFormula('MONTH(DATE(2026, 12, 9))')).toBe(12);
    expect(evalFormula('DAY(DATE(2026, 12, 9))')).toBe(9);
    expect(evalFormula('DAY(EOMONTH(DATE(2024, 2, 10), 0))')).toBe(29);
    expect(evalFormula('MONTH(EDATE(DATE(2026, 1, 31), 1))')).toBe(2);
    expect(evalFormula('DAYS(DATE(2026, 1, 15), DATE(2026, 1, 5))')).toBe(10);
    expect(evalFormula('DATEDIF(DATE(2020, 3, 15), DATE(2026, 3, 15), "Y")')).toBe(6);
    expect(evalFormula('NETWORKDAYS(DATE(2026, 1, 5), DATE(2026, 1, 9))')).toBe(5);
    expect(evalFormula('WEEKDAY(DATE(2026, 1, 5), 2)')).toBe(1); // Monday

    // Finance
    expect(Number(evalFormula('PMT(0.05/12, 12, 12000)'))).toBeCloseTo(-1027.2898, 3);
    expect(Number(evalFormula('FV(0.05, 10, -100, -1000)'))).toBeCloseTo(2886.6839, 3);
    expect(Number(evalFormula('PV(0.05, 10, -100)'))).toBeCloseTo(772.1735, 3);
    expect(Number(evalFormula('NPV(0.1, 100, 100, 100)'))).toBeCloseTo(248.6852, 3);
    expect(Number(evalFormula('IRR({-1000, 400, 400, 400})'))).toBeCloseTo(0.09701, 4);
  });
});

describe('Palier 3 — Formula Auditing (precedents, dependents, step-by-step)', () => {
  it('traces direct precedents (incl. defined names), dependents, and step evaluation', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Model' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 20);
    setFormula(sheet, 'B1', 'SUM(A1:A2) * Rate');
    setFormula(sheet, 'C1', 'B1 + 5');
    wb.definedNames.push({ name: 'Rate', refersTo: 'Model!$D$1' });
    setCellValue(sheet, 'D1', 2);

    const precedents = tracePrecedents(wb, 'Model', 'B1');
    expect(precedents.map((r) => r.rangeA1)).toEqual(['A1:A2', 'D1']);

    const dependents = traceDependents(wb, 'Model', 'B1');
    expect(dependents.map((r) => r.rangeA1)).toEqual(['C1']);

    const evalOut = evaluateFormulaSteps(wb, 'Model', 'B1');
    expect(evalOut.finalResult).toBe('60');
    expect(evalOut.steps.some((s) => s.expression.includes('SUM(A1:A2)') && s.result === '30')).toBe(true);

    const full = auditCellFormula(wb, 'Model', 'B1');
    expect(full.formula).toBe('SUM(A1:A2) * Rate');
    expect(full.finalResult).toBe('60');
  });
});

describe('Palier 3 — Solver persistence (solver_*) and Answer/Sensitivity Report sheet', () => {
  it('persists/reloads SolverModel via hidden defined names and builds a report sheet', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Opt' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 0);
    setCellValue(sheet, 'A2', 0);
    setFormula(sheet, 'B1', '3*A1 + 2*A2');
    setFormula(sheet, 'C1', 'A1 + A2');
    setFormula(sheet, 'C2', '2*A1 + A2');

    const model: SolverModel = {
      objective: 'B1',
      goal: 'max',
      variables: ['A1:A2'],
      constraints: [
        { cell: 'C1', op: '<=', rhs: 10 },
        { cell: 'C2', op: '<=', rhs: 14 },
      ],
      nonNegative: true,
      method: 'simplex',
      sheet: 'Opt',
    };

    saveSolverModelToWorkbook(wb, 'Opt', model);
    expect(wb.definedNames.some((n) => n.name === 'solver_opt' && n.hidden === true)).toBe(true);
    const loaded = loadSolverModelFromWorkbook(wb, 'Opt');
    expect(loaded).toEqual(model);

    const outcome = solveWorkbook(wb, model, { apply: true });
    expect(outcome.status).toBe('optimal');
    expect(outcome.objective).toBeCloseTo(24, 5);

    const reportSheet = createSolverReportSheet(wb, model, outcome, { locale: 'en' });
    expect(reportSheet.name).toBe('Solver Report');
    const texts = [...reportSheet.cells.values()].map((c) => String(c.v ?? ''));
    expect(texts).toContain('Binding');
    expect(texts).toContain('optimal');
  });
});

describe('Palier 3 — Sandboxed JavaScript automation script runner', () => {
  it('runs a valid script on a clone, recalculates formulas, and returns logs', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const sheet = wb.sheets[0]!;
    setCellValue(sheet, 'A1', 10);
    setCellValue(sheet, 'A2', 25);

    const res = runWorkbookScript(
      wb,
      `
      cf.setFormula('A3', 'SUM(A1:A2)');
      cf.setBold('A3', true);
      cf.recalculate();
      cf.log('sum:', cf.getValue('A3'));
      `,
    );

    expect(res.ok).toBe(true);
    expect(res.logs).toEqual(['sum: 35']);
    expect(res.workbook.sheets[0]!.cells.get('A3')?.v).toBe(35);
    // Original workbook untouched!
    expect(wb.sheets[0]!.cells.get('A3')).toBeUndefined();
  });

  it('rejects prototype escapes, shadowed globals, and operation-limit exhaustion', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Safe' });

    const escapeRes = runWorkbookScript(wb, 'const F = ({}).constructor.constructor; F("return 1")();');
    expect(escapeRes.ok).toBe(false);
    expect(escapeRes.error).toContain('constructor');

    const globalRes = runWorkbookScript(wb, 'if (typeof process !== "undefined" || typeof fetch !== "undefined") throw new Error("leaked"); cf.log("isolated");');
    expect(globalRes.ok).toBe(true);
    expect(globalRes.logs).toEqual(['isolated']);

    const limitRes = runWorkbookScript(
      wb,
      'for (let i = 1; i <= 50; i += 1) cf.setValue("A" + i, i);',
      { maxOps: 10 },
    );
    expect(limitRes.ok).toBe(false);
    expect(limitRes.error).toContain('maximum operation limit');
  });
});
