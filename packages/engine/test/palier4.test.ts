import { addSheet, createEmptyWorkbook, partsToSerial, setCellValue, setFormula } from '@cellforge/model';
import { describe, expect, it } from 'vitest';

import { auditCellFormula, calculateWorkbook, parseFormula } from '../src/index.js';

function evalFormula(
  formula: string,
  setup?: (sheet: ReturnType<typeof createEmptyWorkbook>['sheets'][number], wb: ReturnType<typeof createEmptyWorkbook>) => void,
) {
  const wb = createEmptyWorkbook({ firstSheetName: 'Sheet1' });
  const sheet = wb.sheets[0]!;
  setup?.(sheet, wb);
  setFormula(sheet, 'Z1', formula);
  const calc = calculateWorkbook(wb);
  return calc.cells.get(sheet.id)?.get('Z1');
}

describe('Palier 4 engine: 3D refs, whole-row/col refs, dynamic refs & +115 Excel functions', () => {
  it('evaluates 3D worksheet references and audits 3D precedents', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Jan' });
    const q1 = wb.sheets[0]!;
    const q2 = addSheet(wb, 'Feb');
    const q3 = addSheet(wb, 'Mar');
    const total = addSheet(wb, 'Summary');

    setCellValue(q1, 'A1', 100);
    setCellValue(q2, 'A1', 250);
    setCellValue(q3, 'A1', 150);
    setCellValue(q1, 'B1', 10);
    setCellValue(q2, 'B1', 20);
    setCellValue(q3, 'B1', 30);

    setFormula(total, 'A1', 'SUM(Jan:Mar!A1)');
    setFormula(total, 'A2', "AVERAGE('Jan:Mar'!A1:B1)");
    setFormula(total, 'A3', 'SUM(Missing:Mar!A1)');

    const calc = calculateWorkbook(wb);
    expect(calc.cells.get(total.id)?.get('A1')?.value).toBe(500);
    expect(calc.cells.get(total.id)?.get('A2')?.value).toBeCloseTo(560 / 6);
    expect(calc.cells.get(total.id)?.get('A3')?.value).toBe('#REF!');

    const audit = auditCellFormula(wb, 'Summary', 'A1');
    expect(audit.precedents.map((p) => p.sheet)).toEqual(['Jan', 'Feb', 'Mar']);
  });

  it('evaluates whole-column and whole-row references cleanly without array overflow', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Data' });
    const s = wb.sheets[0]!;
    setCellValue(s, 'A1', 10);
    setCellValue(s, 'A2', 20);
    setCellValue(s, 'A3', 30);
    setCellValue(s, 'B1', 'x');
    setCellValue(s, 'B2', 'y');
    setCellValue(s, 'C1', 5);
    setCellValue(s, 'D1', 15);
    setFormula(s, 'E1', 'SUM(A:A)');
    setFormula(s, 'E2', 'SUM($A:$A) + SUM(1:1) - E1');
    setFormula(s, 'E3', 'VLOOKUP(20, A:B, 2, FALSE)');

    expect(parseFormula('SUM(A:A)').t).toBe('call');
    expect(parseFormula('SUM($2:$5)').t).toBe('call');

    const calc = calculateWorkbook(wb);
    expect(calc.cells.get(s.id)?.get('E1')?.value).toBe(60);
    expect(calc.cells.get(s.id)?.get('E3')?.value).toBe('y');
  });

  it('evaluates dynamic reference functions (INDIRECT, OFFSET, ROW, COLUMN, AREAS, ISREF, FORMULATEXT, ISFORMULA, ADDRESS, HYPERLINK, GROUPBY, PIVOTBY, PERCENTOF)', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sheet1' });
    const s = wb.sheets[0]!;
    setCellValue(s, 'A1', 'Cat');
    setCellValue(s, 'B1', 'Reg');
    setCellValue(s, 'C1', 'Val');
    setCellValue(s, 'A2', 'Fruit');
    setCellValue(s, 'B2', 'N');
    setCellValue(s, 'C2', 10);
    setCellValue(s, 'A3', 'Fruit');
    setCellValue(s, 'B3', 'S');
    setCellValue(s, 'C3', 20);
    setCellValue(s, 'A4', 'Veg');
    setCellValue(s, 'B4', 'N');
    setCellValue(s, 'C4', 30);
    setFormula(s, 'D2', 'C2*2');

    setFormula(s, 'F1', 'INDIRECT("C2") + INDIRECT("R3C3", FALSE)');
    setFormula(s, 'F2', 'SUM(OFFSET(C1, 1, 0, 3, 1))');
    setFormula(s, 'F3', 'ROW() * 100 + COLUMN()');
    setFormula(s, 'F4', 'ROW(B5) + COLUMN(D2) + AREAS(A1:C3)');
    setFormula(s, 'F5', 'FORMULATEXT(D2)');
    setFormula(s, 'F6', 'ISFORMULA(D2)');
    setFormula(s, 'F7', 'ISFORMULA(C2)');
    setFormula(s, 'F8', 'ISREF(A1)');
    setFormula(s, 'F9', 'ISREF(123)');
    setFormula(s, 'F10', 'ADDRESS(2, 3, 1, TRUE, "My Sheet")');
    setFormula(s, 'F11', 'ADDRESS(2, 3, 4, FALSE)');
    setFormula(s, 'F12', 'HYPERLINK("https://example.com", "Docs")');
    setFormula(s, 'F13', 'PERCENTOF(C2:C3, C2:C4)');
    setFormula(s, 'H1', 'GROUPBY(A2:A4, C2:C4, LAMBDA(x, SUM(x)), 0, 1, 1)');
    setFormula(s, 'K1', 'PIVOTBY(A2:A4, B2:B4, C2:C4, "SUM", 0, 1)');

    const calc = calculateWorkbook(wb);
    const cells = calc.cells.get(s.id)!;
    expect(cells.get('F1')?.value).toBe(30);
    expect(cells.get('F2')?.value).toBe(60);
    expect(cells.get('F3')?.value).toBe(306);
    expect(cells.get('F4')?.value).toBe(10);
    expect(cells.get('F5')?.value).toBe('=C2*2');
    expect(cells.get('F6')?.value).toBe(true);
    expect(cells.get('F7')?.value).toBe(false);
    expect(cells.get('F8')?.value).toBe(true);
    expect(cells.get('F9')?.value).toBe(false);
    expect(cells.get('F10')?.value).toBe("'My Sheet'!$C$2");
    expect(cells.get('F11')?.value).toBe('R[2]C[3]');
    expect(cells.get('F12')?.value).toBe('Docs');
    expect(cells.get('F13')?.value).toBeCloseTo(0.5);
    expect(cells.get('H1')?.value).toBe('Fruit');
    expect(cells.get('I1')?.value).toBe(30);
    expect(cells.get('H3')?.value).toBe('Total');
    expect(cells.get('I3')?.value).toBe(60);
    expect(cells.get('K2')?.value).toBe('Fruit');
    expect(cells.get('L2')?.value).toBe(10);
    expect(cells.get('M2')?.value).toBe(20);
    expect(cells.get('N2')?.value).toBe(30);
  });

  it('evaluates advanced financial functions', () => {
    const d1 = partsToSerial({ year: 2026, month: 1, day: 1 }, '1900');
    const d2 = partsToSerial({ year: 2027, month: 1, day: 1 }, '1900');
    expect(evalFormula(`XNPV(0.1, {-1000, 1100}, {${d1}, ${d2}})`)?.value).toBeCloseTo(0, 4);
    expect(evalFormula(`XIRR({-1000, 1100}, {${d1}, ${d2}})`)?.value).toBeCloseTo(0.1, 4);
    expect(evalFormula('RATE(12, -100, 1000)')?.value).toBeCloseTo(0.0292285, 5);
    expect(evalFormula('EFFECT(0.12, 12)')?.value).toBeCloseTo(0.126825, 5);
    expect(evalFormula('NOMINAL(0.12682503, 12)')?.value).toBeCloseTo(0.12, 5);
    expect(evalFormula('SLN(10000, 1000, 5)')?.value).toBe(1800);
    expect(evalFormula('SYD(10000, 1000, 5, 1)')?.value).toBe(3000);
    expect(evalFormula('DB(10000, 1000, 5, 1)')?.value).toBeCloseTo(3690, 0);
    expect(evalFormula('DDB(10000, 1000, 5, 1)')?.value).toBe(4000);
    expect(evalFormula('IPMT(0.1/12, 1, 12, 1000)')?.value).toBeCloseTo(-8.33333, 4);
    expect(evalFormula('PPMT(0.1/12, 1, 12, 1000)')?.value).toBeCloseTo(-79.58255, 4);
    expect(evalFormula('CUMIPMT(0.1/12, 12, 1000, 1, 12, 0)')?.value).toBeCloseTo(-54.9906, 3);
    expect(evalFormula('CUMPRINC(0.1/12, 12, 1000, 1, 12, 0)')?.value).toBeCloseTo(-1000, 3);
    expect(evalFormula('MIRR({-120000, 39000, 30000, 21000, 37000, 46000}, 0.1, 0.12)')?.value).toBeCloseTo(0.126094, 4);
  });

  it('evaluates statistical distributions and regression functions', () => {
    expect(evalFormula('NORM.DIST(0, 0, 1, TRUE)')?.value).toBeCloseTo(0.5, 6);
    expect(evalFormula('NORM.DIST(0, 0, 1, FALSE)')?.value).toBeCloseTo(0.398942, 5);
    expect(evalFormula('NORM.INV(0.975, 100, 15)')?.value).toBeCloseTo(129.39946, 3);
    expect(evalFormula('NORM.S.DIST(1.96, TRUE)')?.value).toBeCloseTo(0.975002, 5);
    expect(evalFormula('NORM.S.INV(0.5)')?.value).toBeCloseTo(0, 6);
    expect(evalFormula('LOGNORM.DIST(1, 0, 1, TRUE)')?.value).toBeCloseTo(0.5, 5);
    expect(evalFormula('EXPON.DIST(1, 2, TRUE)')?.value).toBeCloseTo(1 - Math.exp(-2), 6);
    expect(evalFormula('POISSON.DIST(2, 5, FALSE)')?.value).toBeCloseTo(0.084224, 5);
    expect(evalFormula('BINOM.DIST(3, 5, 0.5, FALSE)')?.value).toBeCloseTo(0.3125, 6);
    expect(evalFormula('CHISQ.DIST(3.841459, 1, TRUE)')?.value).toBeCloseTo(0.95, 4);
    expect(evalFormula('T.DIST(0, 10, TRUE)')?.value).toBeCloseTo(0.5, 6);
    expect(evalFormula('T.DIST.2T(2.228139, 10)')?.value).toBeCloseTo(0.05, 4);
    expect(evalFormula('CONFIDENCE.NORM(0.05, 2.5, 50)')?.value).toBeCloseTo(0.69295, 4);

    expect(evalFormula('CORREL({1,2,3,4}, {2,4,6,8})')?.value).toBeCloseTo(1, 6);
    expect(evalFormula('COVARIANCE.P({1,2,3}, {2,4,6})')?.value).toBeCloseTo(4 / 3, 6);
    expect(evalFormula('COVARIANCE.S({1,2,3}, {2,4,6})')?.value).toBeCloseTo(2, 6);
    expect(evalFormula('SLOPE({3,5,7}, {1,2,3})')?.value).toBeCloseTo(2, 6);
    expect(evalFormula('INTERCEPT({3,5,7}, {1,2,3})')?.value).toBeCloseTo(1, 6);
    expect(evalFormula('RSQ({3,5,7}, {1,2,3})')?.value).toBeCloseTo(1, 6);
    expect(evalFormula('FORECAST.LINEAR(5, {3,5,7}, {1,2,3})')?.value).toBeCloseTo(11, 6);
    expect(evalFormula('INDEX(LINEST({3,5,7}, {1,2,3}), 1, 1)')?.value).toBeCloseTo(2, 6);
    expect(evalFormula('INDEX(TREND({3,5,7}, {1,2,3}, {10}), 1, 1)')?.value).toBeCloseTo(21, 6);

    expect(evalFormula('VAR.S(2, 4, 6)')?.value).toBeCloseTo(4, 6);
    expect(evalFormula('VAR.P(2, 4, 6)')?.value).toBeCloseTo(8 / 3, 6);
    expect(evalFormula('AVEDEV(2, 4, 6)')?.value).toBeCloseTo(4 / 3, 6);
    expect(evalFormula('GEOMEAN(4, 9)')?.value).toBeCloseTo(6, 6);
    expect(evalFormula('HARMEAN(2, 6)')?.value).toBeCloseTo(3, 6);
    expect(evalFormula('TRIMMEAN({1, 2, 3, 4, 100}, 0.4)')?.value).toBeCloseTo(3, 6);
    expect(evalFormula('MODE.SNGL(1, 2, 2, 3, 3, 3)')?.value).toBe(3);
    expect(evalFormula('QUARTILE.INC({1, 2, 3, 4, 5}, 3)')?.value).toBe(4);
    expect(evalFormula('PERCENTRANK.INC({1, 2, 3, 4, 5}, 3)')?.value).toBe(0.5);
    expect(evalFormula('SKEW(1, 2, 2, 3, 10)')?.value).toBeGreaterThan(1);
    expect(evalFormula('KURT(1, 2, 3, 4, 20)')?.value).toBeGreaterThan(1);
    expect(evalFormula('COUNTBLANK(A1:A3)', (s) => setCellValue(s, 'A1', 1))?.value).toBe(2);
  });

  it('evaluates math, combinatorics, engineering, bitwise, text, regex, info, and date/time functions', () => {
    expect(evalFormula('SUMSQ(3, 4)')?.value).toBe(25);
    expect(evalFormula('SUMX2MY2({3, 4}, {1, 2})')?.value).toBe(20);
    expect(evalFormula('SUMX2PY2({3, 4}, {1, 2})')?.value).toBe(30);
    expect(evalFormula('SUMXMY2({3, 4}, {1, 2})')?.value).toBe(8);
    expect(evalFormula('QUOTIENT(17, 5)')?.value).toBe(3);
    expect(evalFormula('GCD(24, 36, 60)')?.value).toBe(12);
    expect(evalFormula('LCM(4, 6, 8)')?.value).toBe(24);
    expect(evalFormula('FACT(5)')?.value).toBe(120);
    expect(evalFormula('FACTDOUBLE(7)')?.value).toBe(105);
    expect(evalFormula('COMBIN(6, 2)')?.value).toBe(15);
    expect(evalFormula('COMBINA(4, 2)')?.value).toBe(10);
    expect(evalFormula('PERMUT(5, 2)')?.value).toBe(20);
    expect(evalFormula('EVEN(3.1)')?.value).toBe(4);
    expect(evalFormula('ODD(2.1)')?.value).toBe(3);
    expect(evalFormula('SQRTPI(2)')?.value).toBeCloseTo(Math.sqrt(2 * Math.PI), 6);
    expect(evalFormula('DEGREES(RADIANS(180))')?.value).toBeCloseTo(180, 6);
    expect(evalFormula('ASIN(1) + ACOS(0) + ATAN(1) + ATAN2(1, 1)')?.value).toBeCloseTo(Math.PI * 1.5, 6);
    expect(evalFormula('ASINH(SINH(1)) + ACOSH(COSH(2)) + ATANH(TANH(0.5))')?.value).toBeCloseTo(3.5, 6);
    expect(evalFormula('ROMAN(2026)')?.value).toBe('MMXXVI');
    expect(evalFormula('ARABIC("MMXXVI")')?.value).toBe(2026);
    expect(evalFormula('BASE(255, 16, 4)')?.value).toBe('00FF');
    expect(evalFormula('DECIMAL("FF", 16)')?.value).toBe(255);
    expect(evalFormula('BIN2DEC("1010") + HEX2DEC("1A") + OCT2DEC("17")')?.value).toBe(10 + 26 + 15);
    expect(evalFormula('DEC2BIN(10, 6) & "|" & DEC2HEX(255, 4) & "|" & DEC2OCT(15, 3)')?.value).toBe('001010|00FF|017');
    expect(evalFormula('BITAND(12, 10) + BITOR(12, 10) + BITXOR(12, 10)')?.value).toBe(8 + 14 + 6);
    expect(evalFormula('BITLSHIFT(3, 2) + BITRSHIFT(12, 2)')?.value).toBe(15);
    expect(evalFormula('DELTA(5, 5) + GESTEP(4, 3)')?.value).toBe(2);
    expect(typeof evalFormula('RAND()')?.value).toBe('number');
    const rb = evalFormula('RANDBETWEEN(5, 5)')?.value;
    expect(rb).toBe(5);

    expect(evalFormula('CHAR(65) & CODE("A") & UNICHAR(8364) & UNICODE("€")')?.value).toBe('A65€8364');
    expect(evalFormula('CLEAN("A" & CHAR(7) & "B")')?.value).toBe('AB');
    expect(evalFormula('EXACT("Abc", "abc")')?.value).toBe(false);
    expect(evalFormula('T("hello") & N(TRUE)')?.value).toBe('hello1');
    expect(evalFormula('FIXED(1234.567, 2)')?.value).toBe('1,234.57');
    expect(evalFormula('DOLLAR(-1234.5, 2)')?.value).toBe('($1,234.50)');
    expect(evalFormula('NUMBERVALUE("1 234,50%", ",", " ")')?.value).toBeCloseTo(12.345, 6);
    expect(evalFormula('VALUETOTEXT("hi", 1)')?.value).toBe('"hi"');
    expect(evalFormula('ARRAYTOTEXT({1,2;3,4}, 1)')?.value).toBe('{1,2;3,4}');
    expect(evalFormula('REGEXTEST("Order #42", "#\\d+")')?.value).toBe(true);
    expect(evalFormula('REGEXEXTRACT("Order #42", "\\d+")')?.value).toBe('42');
    expect(evalFormula('REGEXREPLACE("a1b2c3", "\\d", "X", 2)')?.value).toBe('a1bXc3');
    expect(evalFormula('ISLOGICAL(TRUE)')?.value).toBe(true);
    expect(evalFormula('ISNONTEXT(42)')?.value).toBe(true);
    expect(evalFormula('ISERR(1/0)')?.value).toBe(true);
    expect(evalFormula('ISERR(NA())')?.value).toBe(false);
    expect(evalFormula('ISEVEN(4)')?.value).toBe(true);
    expect(evalFormula('ISODD(5)')?.value).toBe(true);
    expect(evalFormula('TYPE("abc")')?.value).toBe(2);
    expect(evalFormula('ERROR.TYPE(#DIV/0!)')?.value).toBe(2);

    expect(evalFormula('TODAY()')?.value).toBeGreaterThan(45_000);
    expect(evalFormula('NOW()')?.value).toBeGreaterThan(45_000);
    expect(evalFormula('HOUR(TIME(14, 35, 20)) * 10000 + MINUTE(TIME(14, 35, 20)) * 100 + SECOND(TIME(14, 35, 20))')?.value).toBe(143520);
    expect(evalFormula('DATEVALUE("2026-06-15")')?.value).toBe(partsToSerial({ year: 2026, month: 6, day: 15 }, '1900'));
    expect(evalFormula('TIMEVALUE("12:00:00 PM")')?.value).toBeCloseTo(0.5, 6);
    expect(evalFormula('ISOWEEKNUM(DATE(2026, 1, 1))')?.value).toBe(1);
    expect(evalFormula('WEEKNUM(DATE(2026, 1, 8), 2)')?.value).toBe(2);
    // 2026-01-02 (Friday) + 1 workday -> 2026-01-05 (Monday)
    expect(evalFormula('WORKDAY(DATE(2026, 1, 2), 1)')?.value).toBe(partsToSerial({ year: 2026, month: 1, day: 5 }, '1900'));
    expect(evalFormula('YEARFRAC(DATE(2026, 1, 1), DATE(2026, 7, 1), 0)')?.value).toBeCloseTo(0.5, 6);
  });
});
