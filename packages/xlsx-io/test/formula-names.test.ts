/**
 * The names a file stores, and the names a formula shows.
 *
 * Excel stores `FILTER` as `_xlfn._xlws.FILTER` and a `LET` name as `_xlpm.x`, and
 * shows neither prefix; a file that leaves them out opens with `#NAME?`.
 */

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { createEmptyWorkbook, setCell, setCellValue } from '@cellforge/model';
import { fromFileFormula, readWorkbook, toFileFormula, writeWorkbook } from '@cellforge/xlsx-io';

describe('writing', () => {
  it.each([
    ['SORT(A1:A3)', '_xlfn._xlws.SORT(A1:A3)'],
    ['FILTER(A1:B3,B1:B3>1)', '_xlfn._xlws.FILTER(A1:B3,B1:B3>1)'],
    ['filter(A1:A3,A1:A3)', '_xlfn._xlws.FILTER(A1:A3,A1:A3)'],
    ['UNIQUE(A1:A3)', '_xlfn.UNIQUE(A1:A3)'],
    ['SEQUENCE(3)', '_xlfn.SEQUENCE(3)'],
    ['XLOOKUP(1,A1:A3,B1:B3)', '_xlfn.XLOOKUP(1,A1:A3,B1:B3)'],
    ['SORT(UNIQUE(A1:A3))', '_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A3))'],
    ['SORTBY(A1:A3,B1:B3,-1)', '_xlfn.SORTBY(A1:A3,B1:B3,-1)'],
    ['MAP(A1:A3,LAMBDA(v,v*2))', '_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))'],
  ])('%s is stored as %s', (formula, stored) => {
    expect(toFileFormula(formula)).toBe(stored);
  });

  it('prefixes the names LET declares, wherever they are used inside it', () => {
    expect(toFileFormula('LET(x,2,y,x*3,x+y)')).toBe('_xlfn.LET(_xlpm.x,2,_xlpm.y,_xlpm.x*3,_xlpm.x+_xlpm.y)');
    expect(toFileFormula('LET(rng,SORT(A1:A3),INDEX(rng,1))')).toBe(
      '_xlfn.LET(_xlpm.rng,_xlfn._xlws.SORT(A1:A3),INDEX(_xlpm.rng,1))',
    );
  });

  it('prefixes a lambda parameter, and a name called like a function only when it is a lambda', () => {
    expect(toFileFormula('LAMBDA(x,y,x*y)(3,4)')).toBe('_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x*_xlpm.y)(3,4)');
    expect(toFileFormula('LET(f,LAMBDA(x,x+1),f(f(1)))')).toBe(
      '_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1),_xlpm.f(_xlpm.f(1)))',
    );
    // A name that happens to be a function is still a function when it is called and not a lambda.
    expect(toFileFormula('LET(sum,2,SUM(sum,1))')).toBe('_xlfn.LET(_xlpm.sum,2,SUM(_xlpm.sum,1))');
  });

  it('keeps the names of nested scopes apart', () => {
    expect(toFileFormula('LET(x,1,LET(y,x,y+x))')).toBe(
      '_xlfn.LET(_xlpm.x,1,_xlfn.LET(_xlpm.y,_xlpm.x,_xlpm.y+_xlpm.x))',
    );
    expect(toFileFormula('LET(x,1,A1+x)+x')).toBe('_xlfn.LET(_xlpm.x,1,A1+_xlpm.x)+x');
  });

  it('writes the spill reference as a call, with its sheet inside', () => {
    expect(toFileFormula('SUM(A1#)')).toBe('SUM(_xlfn.ANCHORARRAY(A1))');
    expect(toFileFormula('ROWS(Sheet2!$B$2#)')).toBe('ROWS(_xlfn.ANCHORARRAY(Sheet2!$B$2))');
    expect(toFileFormula("COUNTA('My sheet'!C3#)")).toBe("COUNTA(_xlfn.ANCHORARRAY('My sheet'!C3))");
    expect(toFileFormula('ANCHORARRAY(A1)')).toBe('_xlfn.ANCHORARRAY(A1)');
  });

  it('prefixes CONCAT and IFNA, handles Unicode LET/LAMBDA names, and does not mis-prefix sheet names', () => {
    expect(toFileFormula('CONCAT("FILTER(",A1,")")')).toBe('_xlfn.CONCAT("FILTER(",A1,")")');
    expect(toFileFormula('IFNA(A1,0)')).toBe('_xlfn.IFNA(A1,0)');
    expect(fromFileFormula('_xlfn.CONCAT("a","b")')).toBe('CONCAT("a","b")');
    expect(fromFileFormula('_xlfn.IFNA(A1,0)')).toBe('IFNA(A1,0)');
    expect(toFileFormula('LET(arr,{1,2},SUM(arr))')).toBe('_xlfn.LET(_xlpm.arr,{1,2},SUM(_xlpm.arr))');
    expect(toFileFormula('LAMBDA(fn,x,fn(x))')).toBe('_xlfn.LAMBDA(_xlpm.fn,_xlpm.x,_xlpm.fn(_xlpm.x))');
    expect(toFileFormula('LET(coût,10,coût*2)')).toBe('_xlfn.LET(_xlpm.coût,10,_xlpm.coût*2)');
    expect(toFileFormula('LET(Data,1,Data+Data!A1)')).toBe('_xlfn.LET(_xlpm.Data,1,_xlpm.Data+Data!A1)');
  });

  it('leaves everything else alone', () => {
    for (const formula of [
      'SUM(A1:A3)',
      'A1+B1',
      '"SORT(A1)"&A1',
      "'SORT'!A1",
      'IF(A1=#N/A,1,2)',
      'ISERROR(#DIV/0!)',
      'CONCATENATE("FILTER(",A1,")")',
      '_xlfn.IFS(A1,1,TRUE,2)',
      'A1',
      '',
    ]) {
      expect(toFileFormula(formula)).toBe(formula);
    }
  });

  it('does not prefix twice', () => {
    expect(toFileFormula('_xlfn.XLOOKUP(1,A1:A3,B1:B3)')).toBe('_xlfn.XLOOKUP(1,A1:A3,B1:B3)');
    expect(toFileFormula('_xlfn._xlws.SORT(A1:A3)')).toBe('_xlfn._xlws.SORT(A1:A3)');
  });
});

describe('reading', () => {
  it.each([
    ['_xlfn._xlws.FILTER(A1:A3,A1:A3>1)', 'FILTER(A1:A3,A1:A3>1)'],
    ['_xlfn._xlws.SORT(_xlfn.UNIQUE(A1:A3))', 'SORT(UNIQUE(A1:A3))'],
    ['_xlfn.XLOOKUP(1,A1:A3,B1:B3)', 'XLOOKUP(1,A1:A3,B1:B3)'],
    ['_xlfn.LET(_xlpm.x,1,_xlpm.x+1)', 'LET(x,1,x+1)'],
    ['_xlfn.LAMBDA(_xlpm.n,_xlpm.n+1)(1)', 'LAMBDA(n,n+1)(1)'],
    ['SUM(_xlfn.ANCHORARRAY(A1))', 'SUM(ANCHORARRAY(A1))'],
  ])('%s shows as %s', (stored, shown) => {
    expect(fromFileFormula(stored)).toBe(shown);
  });

  it('shows a spill reference as the function the grid computes', () => {
    // The grid has no `A1#` operator, but it computes `ANCHORARRAY(A1)`, which is what a file holds.
    expect(fromFileFormula(toFileFormula('SUM(A1#)'))).toBe('SUM(ANCHORARRAY(A1))');
  });

  it('leaves a prefixed name this module does not write', () => {
    expect(fromFileFormula('_xlfn.IFS(A1,1,TRUE,2)')).toBe('_xlfn.IFS(A1,1,TRUE,2)');
    expect(fromFileFormula('_xlfn.TEXTJOIN(",",TRUE,A1:A3)')).toBe('_xlfn.TEXTJOIN(",",TRUE,A1:A3)');
    expect(fromFileFormula('_xlfn._xlws.XLOOKUP(1,A1:A3,B1:B3)')).toBe('_xlfn._xlws.XLOOKUP(1,A1:A3,B1:B3)');
  });

  it('leaves text and quoted sheet names alone', () => {
    expect(fromFileFormula('"_xlfn.SORT(" & A1')).toBe('"_xlfn.SORT(" & A1');
    expect(fromFileFormula("'_xlfn.UNIQUE'!A1")).toBe("'_xlfn.UNIQUE'!A1");
  });

  it('is the inverse of writing', () => {
    for (const formula of [
      'SORT(FILTER(A1:B9,B1:B9>1),2,-1)',
      'LET(x,SEQUENCE(3),y,x*2,SUM(y))',
      'LET(f,LAMBDA(a,b,a+b),f(1,2))',
      'MAP(A1:A3,LAMBDA(v,v*2))',
      'SUM(ANCHORARRAY(A1))+ROWS(ANCHORARRAY(Other!B2))',
      'XLOOKUP("a b",A1:A3,B1:B3,"x",2)',
      'REDUCE(0,A1:A3,LAMBDA(acc,v,acc+v))',
      'IFERROR(UNIQUE(A1:A3),"none")',
    ]) {
      expect(fromFileFormula(toFileFormula(formula))).toBe(formula);
    }
  });
});

describe('through a file', () => {
  it('is stored with the prefixes and read without them', async () => {
    const workbook = createEmptyWorkbook({ firstSheetName: 'Names' });
    const sheet = workbook.sheets[0]!;
    setCellValue(sheet, 'A1', 2);
    setCellValue(sheet, 'A2', 1);
    setCell(sheet, 'C1', { t: 'n', v: 1, f: 'SORT(A1:A2)', F: 'C1:C2', D: true });
    setCell(sheet, 'C2', { t: 'n', v: 2 });
    setCell(sheet, 'E1', { t: 'n', v: 6, f: 'LET(x,2,x*3)' });

    const bytes = await writeWorkbook(workbook);
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);
    expect(xml).toContain('>_xlfn._xlws.SORT(A1:A2)</f>');
    expect(xml).toContain('>_xlfn.LET(_xlpm.x,2,_xlpm.x*3)</f>');

    const cells = (await readWorkbook(bytes)).model.sheets[0]!.cells;
    expect(cells.get('C1')?.f).toBe('SORT(A1:A2)');
    expect(cells.get('E1')?.f).toBe('LET(x,2,x*3)');
  });
});
