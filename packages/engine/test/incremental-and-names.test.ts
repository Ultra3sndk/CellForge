import { describe, expect, it } from 'vitest';
import { addSheet, createEmptyWorkbook, insertTable, setCell } from '@cellforge/model';
import {
  FormulaEngine,
  calculateWorkbook,
  createIncrementalCalculator,
  goalSeekWorkbook,
  solveWorkbook,
} from '../src/index.js';

describe('structured references, defined names, and SUBTOTAL', () => {
  it('evaluates structured table references and SUBTOTAL totals rows', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Sales' });
    const sheet = wb.sheets[0]!;
    setCell(sheet, 'A1', { t: 's', v: 'Item' });
    setCell(sheet, 'B1', { t: 's', v: 'Qty' });
    setCell(sheet, 'C1', { t: 's', v: 'Price' });
    setCell(sheet, 'D1', { t: 's', v: 'Total' });

    setCell(sheet, 'A2', { t: 's', v: 'Pen' });
    setCell(sheet, 'B2', { t: 'n', v: 4 });
    setCell(sheet, 'C2', { t: 'n', v: 2.5 });
    setCell(sheet, 'D2', { t: 'n', f: '[@Qty]*[@Price]' });

    setCell(sheet, 'A3', { t: 's', v: 'Book' });
    setCell(sheet, 'B3', { t: 'n', v: 3 });
    setCell(sheet, 'C3', { t: 'n', v: 10 });
    setCell(sheet, 'D3', { t: 'n', f: '[@Qty]*[@Price]' });

    insertTable(wb, sheet, {
      name: 'Orders',
      range: 'A1:D4',
      headerRow: true,
      totalsRow: true,
      totals: { Qty: 'sum', Price: 'average', Total: 'sum' },
    });

    setCell(sheet, 'F1', { t: 'n', f: 'SUM(Orders[Total])' });
    setCell(sheet, 'F2', { t: 'n', f: 'Orders[[#Totals],[Total]]' });
    setCell(sheet, 'F3', { t: 's', f: 'Orders[[#Headers],[Price]]' });
    setCell(sheet, 'F4', { t: 'n', f: 'SUBTOTAL(104, Orders[Price])' });

    const calc = calculateWorkbook(wb);
    const cells = calc.cells.get(sheet.id)!;
    expect(cells.get('D2')?.value).toBe(10);
    expect(cells.get('D3')?.value).toBe(30);
    expect(cells.get('B4')?.value).toBe(7);
    expect(cells.get('C4')?.value).toBeCloseTo(6.25, 9);
    expect(cells.get('D4')?.value).toBe(40);
    expect(cells.get('F1')?.value).toBe(40);
    expect(cells.get('F2')?.value).toBe(40);
    expect(cells.get('F3')?.value).toBe('Price');
    expect(cells.get('F4')?.value).toBe(10);
    expect(calc.failures).toEqual([]);
  });

  it('resolves workbook-scoped, sheet-scoped, formula, LAMBDA, and cyclic defined names', async () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S1' });
    const s1 = wb.sheets[0]!;
    const s2 = addSheet(wb, 'S2');

    setCell(s1, 'A1', { t: 'n', v: 10 });
    setCell(s1, 'A2', { t: 'n', v: 20 });
    setCell(s1, 'A3', { t: 'n', v: 30 });
    setCell(s1, 'B1', { t: 'n', v: 0.2 });

    wb.definedNames.push(
      { name: 'Data', refersTo: 'S1!$A$1:$A$3' },
      { name: 'TaxRate', refersTo: 'S1!$B$1' },
      { name: 'TaxRate', refersTo: '0.1', sheetId: s2.id },
      { name: 'GrossTotal', refersTo: 'SUM(Data)*(1+TaxRate)' },
      { name: 'Double', refersTo: 'LAMBDA(x, x*2)' },
      { name: 'LoopA', refersTo: 'LoopB+1' },
      { name: 'LoopB', refersTo: 'LoopA+1' },
    );

    setCell(s1, 'C1', { t: 'n', f: 'SUM(Data)' });
    setCell(s1, 'C2', { t: 'n', f: 'GrossTotal' });
    setCell(s1, 'C3', { t: 'n', f: 'Double(A2)' });
    setCell(s1, 'C4', { t: 'n', f: 'LET(TaxRate, 0.5, 100*TaxRate)' });
    setCell(s1, 'C5', { t: 'n', f: 'LoopA' });
    setCell(s1, 'C6', { t: 'n', f: 'DoesNotExist' });
    setCell(s2, 'A1', { t: 'n', f: '100*TaxRate' });
    setCell(s2, 'A2', { t: 'n', f: 'SUM(Data)*TaxRate' });

    const engine = new FormulaEngine(wb);
    const calc = engine.calculate();
    expect(calc.cells.get(s1.id)?.get('C1')?.value).toBe(60);
    expect(calc.cells.get(s1.id)?.get('C2')?.value).toBeCloseTo(72, 9);
    expect(calc.cells.get(s1.id)?.get('C3')?.value).toBe(40);
    expect(calc.cells.get(s1.id)?.get('C4')?.value).toBe(50);
    expect(calc.cells.get(s1.id)?.get('C5')?.value).toBe('#CALC!');
    expect(calc.cells.get(s1.id)?.get('C6')?.value).toBe('#NAME?');
    expect(calc.cells.get(s2.id)?.get('A1')?.value).toBeCloseTo(10, 9);
    expect(calc.cells.get(s2.id)?.get('A2')?.value).toBeCloseTo(6, 9);

    const evaluated = await engine.evaluate({ sheetId: s1.id, formula: '=Double(SUM(Data))' });
    expect(evaluated?.value).toBe(120);
  });
});

describe('IncrementalWorkbookCalculator and Solver integration', () => {
  it('recalculates only dependent formulas on large sheets with exact parity', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Model' });
    const sheet = wb.sheets[0]!;

    // 400 independent formulas in column C
    for (let row = 1; row <= 400; row += 1) {
      setCell(sheet, `D${row}`, { t: 'n', v: row });
      setCell(sheet, `C${row}`, { t: 'n', f: `D${row}*2+1` });
    }

    // Small dependent chain from A1
    setCell(sheet, 'A1', { t: 'n', v: 5 });
    setCell(sheet, 'B1', { t: 'n', f: 'A1*3' });
    setCell(sheet, 'B2', { t: 'n', f: 'B1+10' });
    setCell(sheet, 'B3', { t: 'n', f: 'IF(A1>10, B2*2, B2)' });

    // Large range (>64 cells) dependency on D1:D200
    setCell(sheet, 'E1', { t: 'n', f: 'SUM(D1:D200)' });
    setCell(sheet, 'E2', { t: 'n', f: 'E1+B3' });

    const inc = createIncrementalCalculator(wb);
    const initial = inc.recalculate();
    expect(inc.lastMode).toBe('full');
    expect(inc.lastEvaluatedFormulas).toBe(405);
    expect(initial.cells.get(sheet.id)?.get('B3')?.value).toBe(25);
    expect(initial.cells.get(sheet.id)?.get('E1')?.value).toBe(20100);

    // Mutate A1: only B1, B2, B3, E2 should recalculate (4 formulas instead of 405!)
    setCell(sheet, 'A1', { t: 'n', v: 20 });
    const step1 = inc.recalculate([{ sheetId: sheet.id, key: 'A1' }]);
    expect(inc.lastMode).toBe('incremental');
    expect(inc.lastEvaluatedFormulas).toBe(4);
    expect(step1.cells.get(sheet.id)?.get('B3')?.value).toBe(140);
    expect(step1.cells.get(sheet.id)?.get('E2')?.value).toBe(20240);
    // Initial snapshot must remain untouched
    expect(initial.cells.get(sheet.id)?.get('B3')?.value).toBe(25);

    // Parity against full calculateWorkbook
    const full1 = calculateWorkbook(wb);
    expect(step1.cells.get(sheet.id)?.get('E2')?.value).toBe(full1.cells.get(sheet.id)?.get('E2')?.value);

    // Mutate D150 inside the >64-cell range D1:D200: C150, E1, E2 should recalculate (3 formulas)
    setCell(sheet, 'D150', { t: 'n', v: 1150 });
    const step2 = inc.recalculate([{ sheetId: sheet.id, key: 'D150' }]);
    expect(inc.lastMode).toBe('incremental');
    expect(inc.lastEvaluatedFormulas).toBe(3);
    expect(step2.cells.get(sheet.id)?.get('C150')?.value).toBe(2301);
    expect(step2.cells.get(sheet.id)?.get('E1')?.value).toBe(21100);
    expect(step2.cells.get(sheet.id)?.get('E2')?.value).toBe(21240);

    // Mutate an unreferenced cell Z99: 0 formulas recalculated
    setCell(sheet, 'Z99', { t: 'n', v: 42 });
    inc.recalculate([{ sheetId: sheet.id, key: 'Z99' }]);
    expect(inc.lastMode).toBe('incremental');
    expect(inc.lastEvaluatedFormulas).toBe(0);
  });

  it('tracks dependencies through defined names and falls back safely on dynamic spills', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'S1' });
    const sheet = wb.sheets[0]!;
    setCell(sheet, 'A1', { t: 'n', v: 1 });
    setCell(sheet, 'B1', { t: 'n', f: 'SEQUENCE(A1)' });
    setCell(sheet, 'C1', { t: 'n', v: 10 });
    wb.definedNames.push({ name: 'InputC', refersTo: 'S1!$C$1' });
    setCell(sheet, 'D1', { t: 'n', f: 'InputC*3' });

    const inc = createIncrementalCalculator(wb);
    inc.recalculate();
    expect(inc.lastMode).toBe('full');

    // Editing C1 stays incremental since A1=1 produces a 1x1 non-spill result
    setCell(sheet, 'C1', { t: 'n', v: 25 });
    const r1 = inc.recalculate([{ sheetId: sheet.id, key: 'C1' }]);
    expect(inc.lastMode).toBe('incremental');
    expect(r1.cells.get(sheet.id)?.get('D1')?.value).toBe(75);

    // Setting A1=3 turns B1 into a multi-cell spill -> automatic safe fallback to full pass
    setCell(sheet, 'A1', { t: 'n', v: 3 });
    const r2 = inc.recalculate([{ sheetId: sheet.id, key: 'A1' }]);
    expect(inc.lastMode).toBe('full');
    expect(r2.cells.get(sheet.id)?.get('B1')?.spill).toBe('B1:B3');
    expect(r2.cells.get(sheet.id)?.get('B3')?.value).toBe(3);
  });

  it('runs Goal Seek and Solver cleanly over workbooks using defined names and tables', () => {
    const wb = createEmptyWorkbook({ firstSheetName: 'Plan' });
    const sheet = wb.sheets[0]!;
    // Unrelated background formulas
    for (let row = 1; row <= 150; row += 1) {
      setCell(sheet, `G${row}`, { t: 'n', v: row });
      setCell(sheet, `H${row}`, { t: 'n', f: `G${row}*G${row}` });
    }
    setCell(sheet, 'A1', { t: 'n', v: 10 });
    setCell(sheet, 'A2', { t: 'n', v: 5 });
    wb.definedNames.push({ name: 'Price', refersTo: 'Plan!$A$1' });
    setCell(sheet, 'B1', { t: 'n', f: 'Price*A2 + 25' });

    const gs = goalSeekWorkbook(wb, { target: 'B1', value: 225, changing: 'A1' });
    expect(gs.converged).toBe(true);
    expect(gs.x).toBeCloseTo(40, 6);

    const solved = solveWorkbook(wb, {
      objective: 'B1',
      goal: 'max',
      variables: ['A1', 'A2'],
      constraints: [
        { cell: 'A1', op: '<=', rhs: 20 },
        { cell: 'A2', op: '<=', rhs: 10 },
      ],
    });
    expect(solved.status).toBe('optimal');
    expect(solved.objective).toBeCloseTo(225, 6);
  });
});
