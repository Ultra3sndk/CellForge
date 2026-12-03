/**
 * Evaluation of the dynamic array functions and the lambda family.
 *
 * Every formula is typed into `H1` of a small fixture (see `formula-helpers.ts`)
 * and the values it puts on the sheet are compared, spilled cells included.
 */

import { describe, expect, it } from 'vitest';

import { compareItems, error } from '../src/formula/values.js';
import { compute } from './formula-helpers.js';

const value = (formula: string): unknown => compute(formula).rows[0]?.[0];
const grid = (formula: string): unknown[][] => compute(formula).rows;

describe('SEQUENCE', () => {
  it('counts down a column by default', () => {
    expect(grid('SEQUENCE(3)')).toEqual([[1], [2], [3]]);
  });

  it('fills row by row, from a start and by a step', () => {
    expect(grid('SEQUENCE(2,3,10,5)')).toEqual([
      [10, 15, 20],
      [25, 30, 35],
    ]);
    expect(grid('SEQUENCE(1,3,0,-1)')).toEqual([[0, -1, -2]]);
  });

  it('is a single value when it is a single cell', () => {
    expect(value('SEQUENCE(1)')).toBe(1);
  });

  it('refuses an empty or absurd size', () => {
    expect(value('SEQUENCE(0)')).toBe('#CALC!');
    expect(value('SEQUENCE(3,0)')).toBe('#CALC!');
    expect(value('SEQUENCE(5000,5000)')).toBe('#NUM!');
    expect(value('SEQUENCE("x")')).toBe('#VALUE!');
  });
});

describe('SORT', () => {
  it('sorts ascending by default and descending on request', () => {
    expect(grid('SORT(B1:B6)')).toEqual([[1], [2], [3], [3], [5], [8]]);
    expect(grid('SORT(B1:B6,1,-1)')).toEqual([[8], [5], [3], [3], [2], [1]]);
  });

  it('sorts rows by the column asked for, and keeps equal rows in their order', () => {
    expect(grid('SORT(A1:B6,2,-1)')).toEqual([
      ['fig', 8],
      ['kiwi', 5],
      ['apple', 3],
      ['apple', 3],
      ['pear', 2],
      ['pear', 1],
    ]);
  });

  it('sorts by several columns', () => {
    expect(grid('SORT(A1:B6,{1,2},{1,-1})')).toEqual([
      ['apple', 3],
      ['apple', 3],
      ['fig', 8],
      ['kiwi', 5],
      ['pear', 2],
      ['pear', 1],
    ]);
  });

  it('sorts across columns', () => {
    expect(grid('SORT({3,1,2},1,1,TRUE)')).toEqual([[1, 2, 3]]);
  });

  it('orders numbers before text before logicals, text without regard to case, blanks last', () => {
    expect(grid('SORT({"b";TRUE;2;"A";1})')).toEqual([[1], [2], ['A'], ['b'], [true]]);
    const outcome = compute('SORT(G1:G4)', (sheet) => {
      sheet.cells.set('G1', { t: 'n', v: 2 });
      sheet.cells.set('G3', { t: 'n', v: 1 });
      sheet.cells.set('G4', { t: 'n', v: 3 });
    });
    expect(outcome.rows).toEqual([[1], [2], [3], [0]]);
  });

  it('refuses an index or an order it cannot use', () => {
    expect(value('SORT(B1:B6,2)')).toBe('#VALUE!');
    expect(value('SORT(B1:B6,0)')).toBe('#VALUE!');
    expect(value('SORT(B1:B6,1,2)')).toBe('#VALUE!');
    expect(value('SORT(B1:B6,1,1,"x")')).toBe('#VALUE!');
    expect(value('SORT(A1:B6,{1,2},{1,-1,1})')).toBe('#VALUE!');
  });
});

describe('SORTBY', () => {
  it('sorts one range by another', () => {
    expect(grid('SORTBY(A1:A6,B1:B6,-1)')).toEqual([['fig'], ['kiwi'], ['apple'], ['apple'], ['pear'], ['pear']]);
  });

  it('breaks ties with the next key', () => {
    expect(grid('SORTBY(B1:B6,A1:A6,1,B1:B6,-1)')).toEqual([[3], [3], [8], [5], [2], [1]]);
  });

  it('refuses a key of the wrong shape', () => {
    expect(value('SORTBY(A1:A6,B1:B5)')).toBe('#VALUE!');
    expect(value('SORTBY(A1:A6)')).toBe('#VALUE!');
    expect(value('SORTBY(A1:A6,B1:B6,3)')).toBe('#VALUE!');
  });
});

describe('UNIQUE', () => {
  it('keeps the first of each, in order, without regard to case', () => {
    expect(grid('UNIQUE(A1:A6)')).toEqual([['apple'], ['pear'], ['fig'], ['kiwi']]);
    expect(grid('UNIQUE({"a";"A";"b"})')).toEqual([['a'], ['b']]);
  });

  it('keeps only what appears once on request', () => {
    expect(grid('UNIQUE(A1:A6,FALSE,TRUE)')).toEqual([['fig'], ['kiwi']]);
    expect(value('UNIQUE({1;1},FALSE,TRUE)')).toBe('#CALC!');
  });

  it('compares whole rows', () => {
    expect(grid('UNIQUE(A1:B6)')).toEqual([
      ['apple', 3],
      ['pear', 1],
      ['fig', 8],
      ['pear', 2],
      ['kiwi', 5],
    ]);
  });

  it('compares columns on request', () => {
    expect(grid('UNIQUE({1,1,2;3,3,4},TRUE)')).toEqual([
      [1, 2],
      [3, 4],
    ]);
  });

  it('does not take 1 for the text "1"', () => {
    expect(grid('UNIQUE({1;"1"})')).toEqual([[1], ['1']]);
  });
});

describe('FILTER', () => {
  it('keeps the rows a condition keeps', () => {
    expect(grid('FILTER(A1:B6,B1:B6>4)')).toEqual([
      ['fig', 8],
      ['kiwi', 5],
    ]);
    expect(grid('FILTER(A1:A6,(B1:B6>2)*(A1:A6<>"apple"))')).toEqual([['fig'], ['kiwi']]);
  });

  it('keeps columns when the condition runs across', () => {
    expect(grid('FILTER({1,2,3;4,5,6},{TRUE,FALSE,TRUE})')).toEqual([
      [1, 3],
      [4, 6],
    ]);
  });

  it('takes numbers as logicals', () => {
    expect(grid('FILTER(B1:B6,B1:B6-3)')).toEqual([[1], [8], [2], [5]]);
  });

  it('gives #CALC! for nothing, or the value asked for', () => {
    expect(value('FILTER(A1:A6,B1:B6>100)')).toBe('#CALC!');
    expect(value('FILTER(A1:A6,B1:B6>100,"none")')).toBe('none');
  });

  it('refuses a condition of the wrong shape, or of text', () => {
    expect(value('FILTER(A1:A6,B1:B5>1)')).toBe('#VALUE!');
    expect(value('FILTER(A1:A6,A1:A6)')).toBe('#VALUE!');
  });

  it('passes an error in the condition on', () => {
    expect(value('FILTER(A1:A3,{1;#N/A;1})')).toBe('#N/A');
  });
});

describe('XLOOKUP', () => {
  it('finds a value and returns its neighbour', () => {
    expect(value('XLOOKUP("fig",A1:A6,B1:B6)')).toBe(8);
    expect(value('XLOOKUP("FIG",A1:A6,B1:B6)')).toBe(8);
  });

  it('gives #N/A, or the value asked for, when there is no match', () => {
    expect(value('XLOOKUP("plum",A1:A6,B1:B6)')).toBe('#N/A');
    expect(value('XLOOKUP("plum",A1:A6,B1:B6,"none")')).toBe('none');
  });

  it('searches from the end on request', () => {
    expect(value('XLOOKUP("pear",A1:A6,B1:B6)')).toBe(1);
    expect(value('XLOOKUP("pear",A1:A6,B1:B6,,0,-1)')).toBe(2);
  });

  it('finds the nearest below or above', () => {
    expect(value('XLOOKUP(4,B1:B6,A1:A6,"none",-1)')).toBe('apple');
    expect(value('XLOOKUP(4,B1:B6,A1:A6,"none",1)')).toBe('kiwi');
    expect(value('XLOOKUP(0,B1:B6,A1:A6,"none",-1)')).toBe('none');
    expect(value('XLOOKUP(3,B1:B6,A1:A6,"none",-1)')).toBe('apple');
  });

  it('matches wildcards', () => {
    expect(value('XLOOKUP("k*",A1:A6,B1:B6,,2)')).toBe(5);
    expect(value('XLOOKUP("f?g",A1:A6,B1:B6,,2)')).toBe(8);
    expect(value('XLOOKUP("k*",A1:A6,B1:B6)')).toBe('#N/A');
  });

  it('returns a whole row when the answer has several columns', () => {
    expect(grid('XLOOKUP("fig",A1:A6,A1:B6)')).toEqual([['fig', 8]]);
  });

  it('looks across, and returns a column', () => {
    expect(grid('XLOOKUP(2,D1:E1,D1:E2)')).toEqual([[2], [4]]);
  });

  it('answers each of several values', () => {
    expect(grid('XLOOKUP({"fig";"kiwi";"plum"},A1:A6,B1:B6,0)')).toEqual([[8], [5], [0]]);
  });

  it('refuses arrays that do not line up', () => {
    expect(value('XLOOKUP("fig",A1:A6,B1:B5)')).toBe('#VALUE!');
    expect(value('XLOOKUP("fig",A1:B6,B1:B6)')).toBe('#VALUE!');
    expect(value('XLOOKUP("fig",A1:A6,B1:B6,,9)')).toBe('#VALUE!');
  });

  it('passes an error lookup value on', () => {
    expect(value('XLOOKUP(#DIV/0!,A1:A6,B1:B6)')).toBe('#DIV/0!');
  });
});

describe('LET', () => {
  it('binds names in order', () => {
    expect(value('LET(x,2,y,x*3,x+y)')).toBe(8);
  });

  it('lets an inner name hide an outer one, and leaves the outer alone', () => {
    expect(value('LET(x,1,LET(x,10,x)+x)')).toBe(11);
  });

  it('works on arrays', () => {
    expect(grid('LET(t,SORT(B1:B6),INDEX(t,1))')).toEqual([[1]]);
    expect(grid('LET(r,SEQUENCE(3),r*r)')).toEqual([[1], [4], [9]]);
  });

  it('refuses a shape it cannot read', () => {
    expect(value('LET(x,1)')).toBe('#VALUE!');
    expect(value('LET(x,1,y,2)')).toBe('#VALUE!');
    expect(value('LET(1,1,2)')).toBe('#VALUE!');
  });

  it('reports a name that was never bound', () => {
    expect(value('LET(x,1,y)')).toBe('#NAME?');
  });
});

describe('LAMBDA', () => {
  it('is called right where it is written', () => {
    expect(value('LAMBDA(x,y,x*y)(3,4)')).toBe(12);
  });

  it('is called through a name', () => {
    expect(value('LET(f,LAMBDA(x,x+1),f(f(1)))')).toBe(3);
  });

  it('keeps the names that were visible where it was made', () => {
    expect(value('LET(k,10,add,LAMBDA(x,x+k),LET(k,99,add(1)))')).toBe(11);
  });

  it('is not a value on its own', () => {
    expect(value('LAMBDA(x,x)')).toBe('#CALC!');
  });

  it('refuses the wrong number of arguments', () => {
    expect(value('LAMBDA(x,x)(1,2)')).toBe('#VALUE!');
    expect(value('LAMBDA(x,y,x+y)(1)')).toBe('#NAME?');
  });

  it('cannot call itself, since its own name is not yet bound', () => {
    expect(value('LET(f,LAMBDA(x,f(x)),f(1))')).toBe('#NAME?');
  });

  it('works over arrays', () => {
    expect(grid('LAMBDA(v,v*2)(B1:B3)')).toEqual([[6], [2], [6]]);
  });
});

describe('the lambda helpers', () => {
  it('MAP applies a function to each cell', () => {
    expect(grid('MAP(B1:B3,LAMBDA(v,v*10))')).toEqual([[30], [10], [30]]);
    expect(grid('MAP(B1:B2,B3:B4,LAMBDA(a,b,a+b))')).toEqual([[6], [9]]);
    expect(value('MAP(B1:B2,B3:B5,LAMBDA(a,b,a+b))')).toBe('#VALUE!');
    expect(value('MAP(B1:B2,LAMBDA(a,SEQUENCE(2)))')).toBe('#CALC!');
  });

  it('REDUCE folds an array to a value', () => {
    expect(value('REDUCE(0,B1:B6,LAMBDA(a,v,a+v))')).toBe(22);
    expect(value('REDUCE(B1:B6,LAMBDA(a,v,a+v))')).toBe(22);
    expect(value('REDUCE("",A1:A3,LAMBDA(a,v,a&UPPER(v)))')).toBe('APPLEPEARAPPLE');
  });

  it('SCAN keeps every step', () => {
    expect(grid('SCAN(0,B1:B4,LAMBDA(a,v,a+v))')).toEqual([[3], [4], [7], [15]]);
  });

  it('BYROW and BYCOL reduce each row or column', () => {
    expect(grid('BYROW(D1:E2,LAMBDA(r,SUM(r)))')).toEqual([[3], [7]]);
    expect(grid('BYCOL(D1:E2,LAMBDA(c,MAX(c)))')).toEqual([[3, 4]]);
  });

  it('MAKEARRAY builds from positions', () => {
    expect(grid('MAKEARRAY(2,3,LAMBDA(r,c,r*10+c))')).toEqual([
      [11, 12, 13],
      [21, 22, 23],
    ]);
    expect(value('MAKEARRAY(0,3,LAMBDA(r,c,1))')).toBe('#CALC!');
  });

  it('refuse something that is not a function', () => {
    expect(value('MAP(B1:B3,1)')).toBe('#VALUE!');
    expect(value('REDUCE(0,B1:B3,5)')).toBe('#VALUE!');
  });
});

describe('composition', () => {
  it('reads like the formulas people write', () => {
    expect(grid('SORT(UNIQUE(A1:A6))')).toEqual([['apple'], ['fig'], ['kiwi'], ['pear']]);
    expect(value('INDEX(SORT(B1:B6,1,-1),1)')).toBe(8);
    expect(grid('SORTBY(UNIQUE(A1:A6),XLOOKUP(UNIQUE(A1:A6),A1:A6,B1:B6),-1)')).toEqual([['fig'], ['kiwi'], ['apple'], ['pear']]);
    expect(value('SUM(FILTER(B1:B6,A1:A6="pear"))')).toBe(3);
    expect(value('ROWS(UNIQUE(A1:A6))')).toBe(4);
    expect(value('COLUMNS(A1:B6)')).toBe(2);
  });

  it('reads the names a file writes', () => {
    expect(grid('_xlfn._xlws.SORT(_xlfn._xlws.FILTER(B1:B6,B1:B6>2))')).toEqual([[3], [3], [5], [8]]);
    expect(value('_xlfn.LET(_xlpm.x,5,_xlpm.x*2)')).toBe(10);
    expect(value('_xlfn.XLOOKUP("fig",A1:A6,B1:B6)')).toBe(8);
    expect(value('_xlfn.LAMBDA(_xlpm.n,_xlpm.n+1)(1)')).toBe(2);
  });
});

describe('the operators the functions rely on', () => {
  it('works cell by cell, repeating a single row or column', () => {
    expect(grid('B1:B3*2')).toEqual([[6], [2], [6]]);
    expect(grid('B1:B2+D1:E1')).toEqual([
      [4, 5],
      [2, 3],
    ]);
    expect(grid('A1:A2&"!"')).toEqual([['apple!'], ['pear!']]);
    expect(grid('B1:B3>2')).toEqual([[true], [false], [true]]);
  });

  it('puts #N/A where two shapes do not meet', () => {
    expect(grid('B1:B3+B1:B2')).toEqual([[6], [2], ['#N/A']]);
  });

  it('carries an error through', () => {
    expect(value('1/0')).toBe('#DIV/0!');
    expect(value('1+"x"')).toBe('#VALUE!');
    expect(value('0^-1')).toBe('#DIV/0!');
    expect(value('(-8)^0.5')).toBe('#NUM!');
    expect(value('SUM(1/0,2)')).toBe('#DIV/0!');
  });

  it('compares the way a sheet does', () => {
    expect(value('"a"="A"')).toBe(true);
    expect(value('1="1"')).toBe(false);
    expect(value('"b">"a"')).toBe(true);
    expect(value('2<"a"')).toBe(true);
    expect(value('G1=0')).toBe(true);
    expect(value('G1=""')).toBe(true);
  });

  it('chooses cell by cell in IF, and recovers from errors in IFERROR and IFNA', () => {
    expect(grid('IF(B1:B3>2,"big","small")')).toEqual([['big'], ['small'], ['big']]);
    expect(value('IF(1,"y","n")')).toBe('y');
    expect(value('IF(0,"y")')).toBe(false);
    expect(value('IFERROR(1/0,"oops")')).toBe('oops');
    expect(value('IFNA(1/0,"oops")')).toBe('#DIV/0!');
    expect(value('IFNA(XLOOKUP("x",A1:A6,B1:B6),"missing")')).toBe('missing');
    expect(grid('IFERROR(1/{1;0;2},-1)')).toEqual([[1], [-1], [0.5]]);
  });

  it('does not evaluate the branch it does not take', () => {
    expect(value('IF(TRUE,1,1/0)')).toBe(1);
    expect(value('IFERROR(2,1/0)')).toBe(2);
  });
});

describe('the other functions', () => {
  it('aggregates', () => {
    expect(value('SUM(B1:B6)')).toBe(22);
    expect(value('SUM(B1:B2,10)')).toBe(14);
    expect(value('AVERAGE(B1:B2)')).toBe(2);
    expect(value('AVERAGE(G1:G2)')).toBe('#DIV/0!');
    expect(value('MIN(B1:B6)')).toBe(1);
    expect(value('MAX(B1:B6)')).toBe(8);
    expect(value('COUNT(A1:B6)')).toBe(6);
    expect(value('COUNTA(A1:B6)')).toBe(12);
    expect(value('SUM(A1:A6)')).toBe(0);
  });

  it('does arithmetic and text', () => {
    expect(value('ABS(-2)')).toBe(2);
    expect(value('ROUND(2.5,0)')).toBe(3);
    expect(value('ROUND(-2.5,0)')).toBe(-3);
    expect(value('ROUND(1.005,2)')).toBe(1.01);
    expect(value('INT(-1.5)')).toBe(-2);
    expect(value('MOD(-3,5)')).toBe(2);
    expect(value('MOD(1,0)')).toBe('#DIV/0!');
    expect(value('SQRT(-1)')).toBe('#NUM!');
    expect(value('LEN("héllo")')).toBe(5);
    expect(value('UPPER("ab")&LOWER("CD")')).toBe('ABcd');
    expect(value('TRIM("  a   b ")')).toBe('a b');
    expect(value('CONCAT(A1:A2,"-",B1)')).toBe('applepear-3');
    expect(value('AND(TRUE,1,B1:B2>0)')).toBe(true);
    expect(value('OR(FALSE,B1:B2>5)')).toBe(false);
    expect(value('NOT(0)')).toBe(true);
    expect(value('ISNUMBER(B1)')).toBe(true);
    expect(value('ISTEXT(A1)')).toBe(true);
    expect(value('ISBLANK(G1)')).toBe(true);
    expect(value('ISERROR(1/0)')).toBe(true);
    expect(value('ISNA(XLOOKUP(9,B1:B6,B1:B6))')).toBe(true);
  });

  it('reshapes', () => {
    expect(grid('TRANSPOSE(D1:E2)')).toEqual([
      [1, 3],
      [2, 4],
    ]);
    expect(grid('VSTACK(D1:E1,D2:E2)')).toEqual([
      [1, 2],
      [3, 4],
    ]);
    expect(grid('HSTACK(B1:B2,D1:D2)')).toEqual([
      [3, 1],
      [1, 3],
    ]);
    expect(grid('VSTACK(B1:B2,D1:E1)')).toEqual([[3, '#N/A'], [1, '#N/A'], [1, 2]]);
    expect(value('INDEX(D1:E2,2,1)')).toBe(3);
    expect(grid('INDEX(D1:E2,0,2)')).toEqual([[2], [4]]);
    expect(grid('INDEX(D1:E2,2,0)')).toEqual([[3, 4]]);
    expect(value('INDEX({10,20,30},2)')).toBe(20);
    expect(value('INDEX(D1:E2,3,1)')).toBe('#REF!');
  });

  it('gives #NAME? for what it does not know, never a guess', () => {
    expect(value('NOSUCHFUNCTION(1)')).toBe('#NAME?');
    expect(value('RANDARRAY(2)')).toBe('#NAME?');
    expect(value('undefinedname')).toBe('#NAME?');
  });
});

describe('SUMPRODUCT', () => {
  it('multiplies arrays cell by cell and adds', () => {
    expect(value('SUMPRODUCT(D1:E2,D1:E2)')).toBe(1 + 4 + 9 + 16);
    expect(value('SUMPRODUCT(D1:E1,D2:E2)')).toBe(1 * 3 + 2 * 4);
    expect(value('SUMPRODUCT(D1:E2)')).toBe(10);
  });

  it('counts text as zero, refuses arrays of another shape and passes errors through', () => {
    expect(value('SUMPRODUCT(A1:A2,B1:B2)')).toBe(0);
    expect(value('SUMPRODUCT(D1:E1,D1:D2)')).toBe('#VALUE!');
    expect(value('SUMPRODUCT(D1:E1,D1:E1/0)')).toBe('#DIV/0!');
    expect(value('SUMPRODUCT()')).toBe('#VALUE!');
  });
});

describe('audit regression guards — values, evaluation, and functions', () => {
  it('never leaks Infinity or NaN into computed values', () => {
    expect(value('1e400')).toBe('#NUM!');
    expect(value('1e308*10')).toBe('#NUM!');
    expect(value('1e308+1e308')).toBe('#NUM!');
    expect(value('1e308/1e-10')).toBe('#NUM!');
    expect(value('0^0')).toBe('#NUM!');
    expect(value('0^-1')).toBe('#DIV/0!');
    expect(value('POWER(0,0)')).toBe('#NUM!');
    expect(value('POWER(0,-1)')).toBe('#DIV/0!');
    expect(value('SUM(1e308,1e308)')).toBe('#NUM!');
    expect(value('SUMPRODUCT(1e308,10)')).toBe('#NUM!');
    expect(value('MOD(1e308,1e-10)')).toBe('#NUM!');
    expect(grid('SEQUENCE(2,1,1e308,1e308)')).toEqual([[1e308], ['#NUM!']]);
    expect(value('ROUND(1,309)')).toBe(1);
    expect(value('ROUND(1,-309)')).toBe(0);
    expect(Object.is(value('ROUND(-0.1,0)'), 0)).toBe(true);
    expect(value('ROUND(1.7e308,-308)')).toBe('#NUM!');
  });

  it('rejects non-decimal and non-finite text in toNumber', () => {
    for (const bad of ['"Infinity"', '"-Infinity"', '"1e400"', '"0x10"', '"0b10"', '"0o10"', '"%"', '"   %"']) {
      expect(value(`${bad}+1`), bad).toBe('#VALUE!');
    }
    expect(value('"50%"+0.5')).toBe(1);
  });

  it('sorts accents deterministically near their base letters and distinguishes blanks from errors', () => {
    expect(grid('SORT({"z";"é";"e";"f"})')).toEqual([['e'], ['é'], ['f'], ['z']]);
    expect(value('"e"="é"')).toBe(false);
    expect(value('"é"="É"')).toBe(true);
    expect(compareItems(null, error('#N/A'))).not.toBe(0);
    expect(compareItems(error('#N/A'), null)).not.toBe(0);
    const outcome = compute('SORT(G1:G3)', (sheet) => {
      sheet.cells.set('G1', { t: 'e', v: '#N/A' });
      sheet.cells.set('G3', { t: 'n', v: 1 });
    });
    expect(outcome.rows).toEqual([[1], ['#N/A'], [0]]);
  });

  it('stops deep evaluation trees and exponential lambda recursion with #CALC!', () => {
    const deepSum = Array.from({ length: 300 }, () => '1').join('+');
    expect(value(deepSum)).toBe('#CALC!');
    expect(value('LET(f,LAMBDA(s,n,IF(n<=1,1,s(s,n-1)+s(s,n-2))),f(f,30))')).toBe('#CALC!');
  });

  it('broadcasts 2D arrays in IF, IFERROR, IFNA, and MAP, and handles omitted args and lambdas', () => {
    expect(grid('IF({TRUE;FALSE},{10,20},{30,40})')).toEqual([
      [10, 20],
      [30, 40],
    ]);
    expect(value('IF(FALSE,1,)')).toBe(0);
    expect(value('IF(TRUE,,2)')).toBe(0);
    expect(value('IF(FALSE,1)')).toBe(false);
    expect(value('IFERROR(1/0,)')).toBe(0);
    expect(grid('IFERROR(1/{1;0},{10,20})')).toEqual([
      [1, 1],
      [10, 20],
    ]);
    expect(grid('IFERROR({1;#DIV/0!},{10,20})')).toEqual([
      [1, 1],
      [10, 20],
    ]);
    expect(grid('IFNA({1;#N/A},{10,20})')).toEqual([
      [1, 1],
      [10, 20],
    ]);
    expect(value('IFERROR(LAMBDA(x,x),0)(5)')).toBe(5);
    expect(value('IFERROR(LAMBDA(x,x),0)')).toBe('#CALC!');
    expect(grid('MAP({1;2},{10,20},LAMBDA(a,b,a+b))')).toEqual([
      [11, 21],
      [12, 22],
    ]);
  });

  it('rejects duplicate parameter names in LET and LAMBDA and supports Unicode identifiers', () => {
    expect(value('LET(x,1,x,2,x)')).toBe('#VALUE!');
    expect(value('LAMBDA(x,x,x)(1,2)')).toBe('#VALUE!');
    expect(value('LET(coût,10,coût*2)')).toBe(20);
  });

  it('distinguishes single-cell references from direct literals in aggregates', () => {
    const withBool = (formula: string): unknown =>
      compute(formula, (sheet) => {
        sheet.cells.set('C1', { t: 'b', v: true });
      }).rows[0]?.[0];

    expect(withBool('SUM(A1)')).toBe(0);
    expect(withBool('SUM(C1)')).toBe(0);
    expect(withBool('SUM("5")')).toBe(5);
    expect(withBool('SUM(TRUE)')).toBe(1);
    expect(withBool('SUM("apple")')).toBe('#VALUE!');
    expect(withBool('AVERAGE(G1)')).toBe('#DIV/0!');
    expect(withBool('AVERAGE(A1)')).toBe('#DIV/0!');
    expect(withBool('MIN(3,G1)')).toBe(3);
    expect(withBool('MAX(-5,G1)')).toBe(-5);
    expect(withBool('COUNT(A1)')).toBe(0);
    expect(withBool('COUNT(C1)')).toBe(0);
    expect(withBool('COUNT(G1)')).toBe(0);
    expect(withBool('COUNT("5")')).toBe(1);
    expect(withBool('COUNT(TRUE)')).toBe(1);
    expect(withBool('AND(TRUE,G1)')).toBe(true);
    expect(withBool('AND(TRUE,A1)')).toBe(true);
    expect(withBool('AND(G1)')).toBe('#VALUE!');
    expect(withBool('OR(FALSE,G1)')).toBe(false);
  });

  it('handles 200k elements in MIN/MAX without stack overflow and guards VSTACK/HSTACK', () => {
    expect(value('MIN(SEQUENCE(200000))')).toBe(1);
    expect(value('MAX(SEQUENCE(200000))')).toBe(200000);
    expect(value('VSTACK()')).toBe('#VALUE!');
    expect(value('HSTACK()')).toBe('#VALUE!');
    expect(value('VSTACK(SEQUENCE(1000,1000),SEQUENCE(1001,1000))')).toBe('#NUM!');
  });

  it('calls lambda from the first element in omitted-initial REDUCE/SCAN and allows IFERROR inside REDUCE', () => {
    expect(value('REDUCE(B1:B3,LAMBDA(a,v,a+v*10))')).toBe(70);
    expect(grid('SCAN(,{1;2;3},LAMBDA(a,v,a&v))')).toEqual([['1'], ['12'], ['123']]);
    expect(value('REDUCE(0,{1;#DIV/0!;2},LAMBDA(a,v,a+IFERROR(v,0)))')).toBe(3);
    expect(value('REDUCE(1/0,{1;2},LAMBDA(a,v,IFERROR(a,0)+v))')).toBe(3);
  });

  it('hardens XLOOKUP/XMATCH wildcard matching, approximate blank lookup, and 1x1 lookupArray', () => {
    expect(value('XLOOKUP("a*b",{"a\nb"},{42},,2)')).toBe(42);
    expect(
      value('XLOOKUP("*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*b",{"aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaac"},{1},"miss",2)'),
    ).toBe('miss');
    expect(value('XLOOKUP("a",A1:A6,B1:B6,,2,2)')).toBe('#VALUE!');
    expect(value('XLOOKUP("a",A1:A6,B1:B6,,2,-2)')).toBe('#VALUE!');
    expect(value('XLOOKUP(G1,{1;2;3},{"a";"b";"c"},"none",1)')).toBe('a');
    expect(grid('XLOOKUP("apple",A1,D1:D2)')).toEqual([[1], [3]]);
    expect(value('XMATCH("fig",A1:A6)')).toBe(4);
    expect(value('XMATCH("pear",A1:A6,0,-1)')).toBe(5);
    expect(grid('XMATCH({"fig";"plum"},A1:A6)')).toEqual([[4], ['#N/A']]);
  });

  it('handles ROWS/COLUMNS on lambda, INDEX negative & array indices, ASCII-only TRIM, UNIQUE collisions, TRUE/FALSE/ISOMITTED, and @', () => {
    expect(value('ROWS(LAMBDA(x,x))')).toBe('#CALC!');
    expect(value('COLUMNS(LAMBDA(x,x))')).toBe('#CALC!');
    expect(value('INDEX(D1:E2,-1,1)')).toBe('#VALUE!');
    expect(grid('INDEX(A1:A6,{4;6})')).toEqual([['fig'], ['kiwi']]);
    expect(grid('INDEX(D1:E2,{1;2},{2,1})')).toEqual([
      [2, 1],
      [4, 3],
    ]);
    expect(value('TRIM("\t a  b \n")')).toBe('\t a b \n');
    expect(value('TRIM("\u00A0a\u00A0")')).toBe('\u00A0a\u00A0');
    expect(grid('UNIQUE({"a\u0000s:b","c";"a","b\u0000s:c"})')).toEqual([
      ['a\u0000s:b', 'c'],
      ['a', 'b\u0000s:c'],
    ]);
    expect(value('TRUE()')).toBe(true);
    expect(value('FALSE()')).toBe(false);
    expect(value('LAMBDA(x,y,IF(ISOMITTED(y),x*2,x+y))(5)')).toBe(10);
    expect(value('LAMBDA(x,y,IF(ISOMITTED(y),x*2,x+y))(5,3)')).toBe(8);
    expect(value('@SEQUENCE(3)')).toBe(1);
    expect(value('@B1:B6')).toBe(3);
  });
});
