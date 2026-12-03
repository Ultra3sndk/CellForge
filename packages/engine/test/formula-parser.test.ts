/**
 * The formula parser.
 */

import { describe, expect, it } from 'vitest';

import { FormulaSyntaxError, parseFormula, type FormulaNode } from '@cellforge/engine';

/** Renders a tree as a compact string, so that precedence can be read at a glance. */
function show(node: FormulaNode | null): string {
  if (node === null) return '_';
  switch (node.t) {
    case 'num':
      return String(node.v);
    case 'str':
      return JSON.stringify(node.v);
    case 'bool':
      return node.v ? 'TRUE' : 'FALSE';
    case 'err':
      return node.v;
    case 'ref': {
      const letter = (col: number): string => String.fromCharCode(65 + col);
      const one = (at: { row: number; col: number }): string => `${letter(at.col)}${at.row + 1}`;
      const text = node.from.row === node.to.row && node.from.col === node.to.col ? one(node.from) : `${one(node.from)}:${one(node.to)}`;
      return node.sheet === undefined ? text : `${node.sheet}!${text}`;
    }
    case 'name':
      return `$${node.name}`;
    case 'call':
      return `${node.name}(${node.args.map(show).join(' ')})`;
    case 'invoke':
      return `<${show(node.callee)}>(${node.args.map(show).join(' ')})`;
    case 'unary':
      return `(${node.op}${show(node.arg)})`;
    case 'binary':
      return `(${show(node.left)} ${node.op} ${show(node.right)})`;
    case 'percent':
      return `(${show(node.arg)}%)`;
    case 'spill':
      return `(${show(node.arg)}#)`;
    case 'array':
      return `{${node.rows.map((row) => row.map(show).join(',')).join(';')}}`;
  }
}

const shown = (text: string): string => show(parseFormula(text));

describe('operators', () => {
  it('follows the precedence of a sheet', () => {
    expect(shown('1+2*3')).toBe('(1 + (2 * 3))');
    expect(shown('(1+2)*3')).toBe('((1 + 2) * 3)');
    expect(shown('1&2+3')).toBe('(1 & (2 + 3))');
    expect(shown('1+2=3')).toBe('((1 + 2) = 3)');
    expect(shown('A1&"x"="yx"')).toBe('((A1 & "x") = "yx")');
  });

  it('binds a leading minus tighter than the power, and the power to the left', () => {
    expect(shown('-2^2')).toBe('((-2) ^ 2)');
    expect(shown('2^3^2')).toBe('((2 ^ 3) ^ 2)');
    expect(shown('--1')).toBe('(-(-1))');
    expect(shown('50%*2')).toBe('((50%) * 2)');
  });

  it('reads the comparison operators of two characters', () => {
    expect(shown('1<>2')).toBe('(1 <> 2)');
    expect(shown('1<=2')).toBe('(1 <= 2)');
    expect(shown('1>=2')).toBe('(1 >= 2)');
  });
});

describe('literals', () => {
  it('reads numbers, text with doubled quotes, logicals, and error values', () => {
    expect(shown('1.5e3')).toBe('1500');
    expect(shown('.5')).toBe('0.5');
    expect(shown('"say ""hi"""')).toBe('"say \\"hi\\""');
    expect(shown('true')).toBe('TRUE');
    expect(shown('#N/A')).toBe('#N/A');
    expect(shown('#DIV/0!')).toBe('#DIV/0!');
    expect(shown('#SPILL!')).toBe('#SPILL!');
  });

  it('reads array constants, with a semicolon between rows', () => {
    expect(shown('{1,2;3,4}')).toBe('{1,2;3,4}');
    expect(shown('{"a","b"}')).toBe('{"a","b"}');
    expect(shown('{-1,2}')).toBe('{(-1),2}');
  });
});

describe('references', () => {
  it('reads cells, ranges, absolute markers, and sheets', () => {
    expect(shown('A1')).toBe('A1');
    expect(shown('$B$2')).toBe('B2');
    expect(shown('a1:b3')).toBe('A1:B3');
    expect(shown('B3:A1')).toBe('A1:B3');
    expect(shown("Sheet2!A1:B2")).toBe('Sheet2!A1:B2');
    expect(shown("'My ''sheet'!C3")).toBe("My 'sheet!C3");
  });

  it('reads the spill reference', () => {
    expect(shown('SUM(A1#)')).toBe('SUM((A1#))');
  });

  it('reads Unicode unquoted sheet names and identifiers', () => {
    expect(shown('Prêt!B3')).toBe('Prêt!B3');
    expect(shown('Données!A1:B2')).toBe('Données!A1:B2');
    expect(shown('LET(coût,10,coût*2)')).toBe('LET($COÛT 10 ($COÛT * 2))');
    expect(shown('Sheet1!A1:Sheet1!B2')).toBe('Sheet1!A1:B2');
  });

  it('reads the implicit intersection operator @', () => {
    expect(shown('@A1:A3')).toBe('(@A1:A3)');
    expect(shown('-@A1:A3')).toBe('(-(@A1:A3))');
    expect(shown('@A1#')).toBe('(@(A1#))');
    expect(shown('@SEQUENCE(3)')).toBe('(@SEQUENCE(3))');
  });

  it('tells a name from a cell, and a function from a name', () => {
    expect(shown('LET(x,1,x)')).toBe('LET($X 1 $X)');
    expect(shown('LOG10(100)')).toBe('LOG10(100)');
    expect(shown('ABCD1')).toBe('$ABCD1');
    expect(shown('M01')).toBe('$M01');
    expect(shown('Q01')).toBe('$Q01');
    expect(shown('rate')).toBe('$RATE');
  });
});

describe('calls', () => {
  it('reads arguments, including omitted ones', () => {
    expect(shown('SORT(A1:A3,,-1)')).toBe('SORT(A1:A3 _ (-1))');
    expect(shown('IF(A1,1,)')).toBe('IF(A1 1 _)');
    expect(shown('NOW()')).toBe('NOW()');
  });

  it('reads a call applied to arguments', () => {
    expect(shown('LAMBDA(x,x+1)(3)')).toBe('<LAMBDA($X ($X + 1))>(3)');
  });

  it('drops the prefixes a file carries in front of newer functions and parameters', () => {
    expect(shown('_xlfn._xlws.FILTER(A1:A3,A1:A3>1)')).toBe('FILTER(A1:A3 (A1:A3 > 1))');
    expect(shown('_xlfn.XLOOKUP(1,A1:A2,B1:B2)')).toBe('XLOOKUP(1 A1:A2 B1:B2)');
    expect(shown('_xlfn.LET(_xlpm.x,1,_xlpm.x+1)')).toBe('LET($X 1 ($X + 1))');
  });

  it('accepts a leading equals sign', () => {
    expect(shown('=1+1')).toBe('(1 + 1)');
  });
});

describe('what it refuses', () => {
  it.each([
    ['', 'empty'],
    ['1+', 'too soon'],
    ['SUM(1,2', 'Expected'],
    ['"open', 'Unterminated'],
    ['1 2', 'after the formula'],
    ['A:A', 'Whole row and column'],
    ['1 ? 2', 'Unexpected'],
    ["'sheet'", 'must be a sheet'],
    ['$A$0', 'Invalid cell reference'],
    ['$XFE$1', 'Invalid cell reference'],
    ['$A$01', 'Invalid cell reference'],
    ['$A$1(2)', 'Invalid cell reference'],
    ['$A$1!B1', 'Invalid sheet name'],
    ['Sheet1!A1:Sheet2!B2', '3D sheet ranges'],
    ['A1:Sheet2!B2', '3D sheet ranges'],
    ['{A1}', 'literal values'],
    ['{SUM(1,2)}', 'literal values'],
    ['{{1,2}}', 'literal values'],
    ['{1+2}', 'Expected'],
    ['{}', 'literal values'],
  ])('rejects %j', (text, reason) => {
    expect(() => parseFormula(text)).toThrow(FormulaSyntaxError);
    expect(() => parseFormula(text)).toThrow(new RegExp(reason, 'i'));
  });

  it('rejects deeply nested formulas with FormulaSyntaxError instead of overflowing the stack', () => {
    const deepParens = `${'('.repeat(200)}1${')'.repeat(200)}`;
    const deepUnary = `${'-'.repeat(200)}1`;
    const deepCalls = `${'SUM('.repeat(200)}1${')'.repeat(200)}`;
    expect(() => parseFormula(deepParens)).toThrow(FormulaSyntaxError);
    expect(() => parseFormula(deepUnary)).toThrow(FormulaSyntaxError);
    expect(() => parseFormula(deepCalls)).toThrow(FormulaSyntaxError);
  });

  it('tokenizes large flat formulas in linear time', () => {
    const formula = Array.from({ length: 3000 }, (_, i) => `A${(i % 10) + 1}`).join('+');
    expect(parseFormula(formula).t).toBe('binary');
  });
});
