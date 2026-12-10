/**
 * Formula text to syntax tree.
 *
 * Covers what the dynamic array functions need to be written naturally: numbers,
 * text, logicals, error literals, cell and range references (also qualified by a
 * sheet), array constants, the arithmetic, concatenation and comparison
 * operators, percent, the spill reference `A1#`, function calls, names, and a
 * call applied to a call — `LAMBDA(x, x + 1)(3)`.
 *
 * Out of scope, and reported as a syntax error rather than guessed at: whole row
 * and column references, the union and intersection operators, structured table
 * references, and defined names that refer to ranges.
 */

import {
  EXCEL_ERROR_VALUES,
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  columnNameToIndex,
  type CellRef,
  type ErrorValue,
} from '@cellforge/model';

/** A node of a parsed formula. */
export type Node =
  | { readonly t: 'num'; readonly v: number }
  | { readonly t: 'str'; readonly v: string }
  | { readonly t: 'bool'; readonly v: boolean }
  | { readonly t: 'err'; readonly v: ErrorValue }
  | {
      readonly t: 'ref';
      readonly sheet?: string;
      readonly endSheet?: string;
      readonly from: CellRef;
      readonly to: CellRef;
      readonly wholeCol?: boolean;
      readonly wholeRow?: boolean;
    }
  | { readonly t: 'name'; readonly name: string }
  | { readonly t: 'call'; readonly name: string; readonly args: readonly (Node | null)[] }
  | { readonly t: 'invoke'; readonly callee: Node; readonly args: readonly (Node | null)[] }
  | { readonly t: 'unary'; readonly op: '-' | '+' | '@'; readonly arg: Node }
  | { readonly t: 'binary'; readonly op: BinaryOperator; readonly left: Node; readonly right: Node }
  | { readonly t: 'percent'; readonly arg: Node }
  | { readonly t: 'spill'; readonly arg: Node }
  | { readonly t: 'array'; readonly rows: readonly (readonly Node[])[] };

/** Binary operators, by the text that spells them. */
export type BinaryOperator = '+' | '-' | '*' | '/' | '^' | '&' | '=' | '<>' | '<' | '>' | '<=' | '>=';

/** A formula that cannot be read. */
export class FormulaSyntaxError extends Error {
  /**
   * @param message What is wrong.
   * @param position Offset of the problem in the formula text.
   */
  constructor(
    message: string,
    readonly position: number,
  ) {
    super(message);
    this.name = 'FormulaSyntaxError';
  }
}

type Token =
  | { readonly type: 'num'; readonly value: number; readonly pos: number }
  | { readonly type: 'str'; readonly value: string; readonly pos: number }
  | { readonly type: 'err'; readonly value: ErrorValue; readonly pos: number }
  | { readonly type: 'ident'; readonly value: string; readonly pos: number; readonly call: boolean }
  | { readonly type: 'ref'; readonly value: CellRef; readonly pos: number }
  | { readonly type: 'colRange'; readonly fromCol: number; readonly toCol: number; readonly pos: number }
  | { readonly type: 'rowRange'; readonly fromRow: number; readonly toRow: number; readonly pos: number }
  | { readonly type: 'sheet'; readonly value: string; readonly endSheet?: string; readonly pos: number }
  | { readonly type: 'op'; readonly value: string; readonly pos: number }
  | { readonly type: 'eof'; readonly pos: number };

/** Prefixes Excel writes in front of names it added after 2007, and before a parameter. */
const FILE_PREFIX = /^(?:_xl(?:fn|ws|pm)\.)+/i;

/** Deepest syntactic nesting accepted before refusing a formula. */
const MAX_PARSE_DEPTH = 128;

const SORTED_ERROR_VALUES = [...EXCEL_ERROR_VALUES].sort((a, b) => b.length - a.length);
const MAX_ERROR_LENGTH = SORTED_ERROR_VALUES[0]?.length ?? 0;

const NUMBER_AT = /(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/y;
const IDENT_START = /[\p{L}_]/u;
const IDENT_AT = /[\p{L}_][\p{L}\p{N}_.]*/yu;
const REF_AT = /\$?[A-Za-z]{1,3}\$?\d+/y;
const CELL_REF = /^\$?([A-Za-z]{1,3})\$?([1-9]\d*)$/;
const WHOLE_COL_AT = /\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![\p{L}\p{N}_.!])/yu;
const WHOLE_ROW_AT = /\$?([1-9]\d*):\$?([1-9]\d*)(?![\d.])/y;
const SHEET_3D_AT = /([\p{L}_][\p{L}\p{N}_.]*):([\p{L}_][\p{L}\p{N}_.]*)!/yu;

/**
 * Reads a cell reference from a word, when the word is one.
 *
 * @param word Word to read.
 * @returns The cell, or `undefined` for a name that merely looks like one (`ABCD1`, `M01`).
 */
function cellOf(word: string): CellRef | undefined {
  const match = CELL_REF.exec(word);
  if (match === null) return undefined;
  const col = columnNameToIndex(match[1]!.toUpperCase());
  const row = Number(match[2]) - 1;
  if (col === undefined || row < 0 || row > 1_048_575) return undefined;
  return { row, col };
}

function tokenize(text: string): Token[] {
  const tokens: Token[] = [];
  let at = 0;
  while (at < text.length) {
    const char = text[at]!;
    if (/\s/.test(char)) {
      at += 1;
      continue;
    }

    if (char === '"') {
      let end = at + 1;
      let start = end;
      let value = '';
      for (;;) {
        if (end >= text.length) throw new FormulaSyntaxError('Unterminated text', at);
        if (text[end] === '"') {
          value += text.slice(start, end);
          if (text[end + 1] === '"') {
            value += '"';
            end += 2;
            start = end;
            continue;
          }
          break;
        }
        end += 1;
      }
      tokens.push({ type: 'str', value, pos: at });
      at = end + 1;
      continue;
    }

    if (char === "'") {
      let end = at + 1;
      let start = end;
      let name = '';
      for (;;) {
        if (end >= text.length) throw new FormulaSyntaxError('Unterminated sheet name', at);
        if (text[end] === "'") {
          name += text.slice(start, end);
          if (text[end + 1] === "'") {
            name += "'";
            end += 2;
            start = end;
            continue;
          }
          break;
        }
        end += 1;
      }
      if (text[end + 1] !== '!') throw new FormulaSyntaxError('A quoted name must be a sheet', at);
      const colon = name.indexOf(':');
      if (colon > 0 && colon < name.length - 1 && name.indexOf(':', colon + 1) < 0) {
        tokens.push({
          type: 'sheet',
          value: name.slice(0, colon),
          endSheet: name.slice(colon + 1),
          pos: at,
        });
      } else {
        tokens.push({ type: 'sheet', value: name, pos: at });
      }
      at = end + 2;
      continue;
    }

    if (char === '#') {
      const upper = text.slice(at, at + MAX_ERROR_LENGTH).toUpperCase();
      const known = SORTED_ERROR_VALUES.find((code) => upper.startsWith(code));
      if (known !== undefined) {
        tokens.push({ type: 'err', value: known, pos: at });
        at += known.length;
      } else {
        tokens.push({ type: 'op', value: '#', pos: at });
        at += 1;
      }
      continue;
    }

    if (char === '$' && /\d/.test(text[at + 1] ?? '')) {
      WHOLE_ROW_AT.lastIndex = at;
      const rowMatch = WHOLE_ROW_AT.exec(text);
      if (rowMatch !== null) {
        const r1 = Number(rowMatch[1]) - 1;
        const r2 = Number(rowMatch[2]) - 1;
        if (r1 >= 0 && r1 <= MAX_ROW_INDEX && r2 >= 0 && r2 <= MAX_ROW_INDEX) {
          tokens.push({ type: 'rowRange', fromRow: Math.min(r1, r2), toRow: Math.max(r1, r2), pos: at });
          at += rowMatch[0].length;
          continue;
        }
      }
    }

    if ((char >= '0' && char <= '9') || (char === '.' && /\d/.test(text[at + 1] ?? ''))) {
      if (char >= '1' && char <= '9') {
        WHOLE_ROW_AT.lastIndex = at;
        const rowMatch = WHOLE_ROW_AT.exec(text);
        if (rowMatch !== null) {
          const r1 = Number(rowMatch[1]) - 1;
          const r2 = Number(rowMatch[2]) - 1;
          if (r1 >= 0 && r1 <= MAX_ROW_INDEX && r2 >= 0 && r2 <= MAX_ROW_INDEX) {
            tokens.push({ type: 'rowRange', fromRow: Math.min(r1, r2), toRow: Math.max(r1, r2), pos: at });
            at += rowMatch[0].length;
            continue;
          }
        }
      }
      NUMBER_AT.lastIndex = at;
      const number = NUMBER_AT.exec(text);
      if (number !== null) {
        tokens.push({ type: 'num', value: Number(number[0]), pos: at });
        at += number[0].length;
        continue;
      }
    }

    if (char === '$' || IDENT_START.test(char)) {
      if (char !== '$' && tokens[tokens.length - 1]?.type !== 'sheet') {
        SHEET_3D_AT.lastIndex = at;
        const sheet3d = SHEET_3D_AT.exec(text);
        if (sheet3d !== null && cellOf(sheet3d[1]!) === undefined && cellOf(sheet3d[2]!) === undefined) {
          tokens.push({ type: 'sheet', value: sheet3d[1]!, endSheet: sheet3d[2]!, pos: at });
          at += sheet3d[0].length;
          continue;
        }
      }
      WHOLE_COL_AT.lastIndex = at;
      const colMatch = WHOLE_COL_AT.exec(text);
      if (colMatch !== null) {
        const c1 = columnNameToIndex(colMatch[1]!.toUpperCase());
        const c2 = columnNameToIndex(colMatch[2]!.toUpperCase());
        if (c1 !== undefined && c2 !== undefined) {
          tokens.push({ type: 'colRange', fromCol: Math.min(c1, c2), toCol: Math.max(c1, c2), pos: at });
          at += colMatch[0].length;
          continue;
        }
      }
      REF_AT.lastIndex = at;
      const reference = REF_AT.exec(text);
      IDENT_AT.lastIndex = at;
      const word = IDENT_AT.exec(text);
      // A reference is the whole word: `A1` is one, `A1B` and `LOG10(` are names.
      const spelled =
        reference !== null && (word === null || reference[0].length >= word[0].length) ? reference[0] : word?.[0];
      if (spelled === undefined) throw new FormulaSyntaxError(`Unexpected "${char}"`, at);
      const end = at + spelled.length;
      const hasDollar = spelled.includes('$');
      if (text[end] === '!') {
        if (hasDollar) throw new FormulaSyntaxError(`Invalid sheet name "${spelled}"`, at);
        tokens.push({ type: 'sheet', value: spelled, pos: at });
        at = end + 1;
        continue;
      }
      let look = end;
      while (look < text.length && /\s/.test(text[look]!)) look += 1;
      const next = text[look];
      const cell = next === '(' ? undefined : cellOf(spelled);
      if (cell !== undefined) {
        tokens.push({ type: 'ref', value: cell, pos: at });
      } else if (hasDollar) {
        throw new FormulaSyntaxError(`Invalid cell reference "${spelled}"`, at);
      } else {
        const stripped = spelled.replace(FILE_PREFIX, '');
        tokens.push({ type: 'ident', value: stripped === '' ? spelled : stripped, pos: at, call: next === '(' });
      }
      at = end;
      continue;
    }

    const two = text.slice(at, at + 2);
    if (two === '<>' || two === '<=' || two === '>=') {
      tokens.push({ type: 'op', value: two, pos: at });
      at += 2;
      continue;
    }
    if ('+-*/^&=<>(),;:{}%@'.includes(char)) {
      tokens.push({ type: 'op', value: char, pos: at });
      at += 1;
      continue;
    }
    throw new FormulaSyntaxError(`Unexpected "${char}"`, at);
  }
  tokens.push({ type: 'eof', pos: text.length });
  return tokens;
}

class Parser {
  readonly #tokens: Token[];
  #at = 0;
  #depth = 0;

  constructor(tokens: Token[]) {
    this.#tokens = tokens;
  }

  parse(): Node {
    const node = this.#comparison();
    const token = this.#peek();
    if (token.type === 'op' && token.value === ':') {
      throw new FormulaSyntaxError('Whole row and column references are not supported', token.pos);
    }
    if (token.type !== 'eof') throw new FormulaSyntaxError('Unexpected token after the formula', token.pos);
    return node;
  }

  #withDepth<T>(pos: number, parse: () => T): T {
    if (this.#depth >= MAX_PARSE_DEPTH) {
      throw new FormulaSyntaxError('Formula is nested too deeply', pos);
    }
    this.#depth += 1;
    try {
      return parse();
    } finally {
      this.#depth -= 1;
    }
  }

  #peek(): Token {
    return this.#tokens[this.#at]!;
  }

  #next(): Token {
    const token = this.#tokens[this.#at]!;
    if (token.type !== 'eof') this.#at += 1;
    return token;
  }

  #isOp(value: string): boolean {
    const token = this.#peek();
    return token.type === 'op' && token.value === value;
  }

  #expect(value: string): void {
    const token = this.#next();
    if (token.type !== 'op' || token.value !== value) throw new FormulaSyntaxError(`Expected "${value}"`, token.pos);
  }

  #comparison(): Node {
    let left = this.#concatenation();
    for (;;) {
      const token = this.#peek();
      if (token.type === 'op' && ['=', '<>', '<', '>', '<=', '>='].includes(token.value)) {
        this.#next();
        left = { t: 'binary', op: token.value as BinaryOperator, left, right: this.#concatenation() };
      } else return left;
    }
  }

  #concatenation(): Node {
    let left = this.#additive();
    while (this.#isOp('&')) {
      this.#next();
      left = { t: 'binary', op: '&', left, right: this.#additive() };
    }
    return left;
  }

  #additive(): Node {
    let left = this.#multiplicative();
    for (;;) {
      const token = this.#peek();
      if (token.type === 'op' && (token.value === '+' || token.value === '-')) {
        this.#next();
        left = { t: 'binary', op: token.value, left, right: this.#multiplicative() };
      } else return left;
    }
  }

  #multiplicative(): Node {
    let left = this.#power();
    for (;;) {
      const token = this.#peek();
      if (token.type === 'op' && (token.value === '*' || token.value === '/')) {
        this.#next();
        left = { t: 'binary', op: token.value, left, right: this.#power() };
      } else return left;
    }
  }

  // Excel binds a leading minus tighter than `^`, so `-2^2` is 4, and `^` groups left to right.
  #power(): Node {
    let left = this.#unary();
    while (this.#isOp('^')) {
      this.#next();
      left = { t: 'binary', op: '^', left, right: this.#unary() };
    }
    return left;
  }

  #unary(): Node {
    const token = this.#peek();
    if (token.type === 'op' && (token.value === '-' || token.value === '+' || token.value === '@')) {
      this.#next();
      const op = token.value;
      return this.#withDepth(token.pos, () => ({ t: 'unary', op, arg: this.#unary() }));
    }
    return this.#postfix();
  }

  #postfix(): Node {
    let node = this.#primary();
    for (;;) {
      if (this.#isOp('%')) {
        this.#next();
        node = { t: 'percent', arg: node };
      } else if (this.#isOp('#')) {
        this.#next();
        node = { t: 'spill', arg: node };
      } else if (this.#isOp('(')) {
        const open = this.#next();
        node = this.#withDepth(open.pos, () => ({ t: 'invoke', callee: node, args: this.#arguments() }));
      } else return node;
    }
  }

  #arguments(): (Node | null)[] {
    const args: (Node | null)[] = [];
    if (this.#isOp(')')) {
      this.#next();
      return args;
    }
    for (;;) {
      if (this.#isOp(',') || this.#isOp(')')) args.push(null);
      else args.push(this.#comparison());
      if (this.#isOp(',')) {
        this.#next();
        continue;
      }
      this.#expect(')');
      return args;
    }
  }

  #reference(): Node {
    let sheet: string | undefined;
    let endSheet: string | undefined;
    let token = this.#next();
    if (token.type === 'sheet') {
      sheet = token.value;
      endSheet = token.endSheet;
      token = this.#next();
    }
    if (token.type === 'colRange') {
      return {
        t: 'ref',
        ...(sheet === undefined ? {} : { sheet }),
        ...(endSheet === undefined ? {} : { endSheet }),
        from: { row: 0, col: token.fromCol },
        to: { row: MAX_ROW_INDEX, col: token.toCol },
        wholeCol: true,
      };
    }
    if (token.type === 'rowRange') {
      return {
        t: 'ref',
        ...(sheet === undefined ? {} : { sheet }),
        ...(endSheet === undefined ? {} : { endSheet }),
        from: { row: token.fromRow, col: 0 },
        to: { row: token.toRow, col: MAX_COLUMN_INDEX },
        wholeRow: true,
      };
    }
    if (token.type !== 'ref') throw new FormulaSyntaxError('Expected a cell reference', token.pos);
    const from = token.value;
    let to = from;
    if (this.#isOp(':')) {
      this.#next();
      const end = this.#next();
      if (end.type === 'sheet') {
        if (sheet === undefined || endSheet !== undefined || end.value.toLowerCase() !== sheet.toLowerCase()) {
          throw new FormulaSyntaxError('3D sheet ranges are not supported', end.pos);
        }
        const after = this.#next();
        if (after.type !== 'ref') throw new FormulaSyntaxError('Expected a cell reference', after.pos);
        to = after.value;
      } else if (end.type === 'ref') to = end.value;
      else throw new FormulaSyntaxError('Whole row and column references are not supported', end.pos);
    }
    return {
      t: 'ref',
      ...(sheet === undefined ? {} : { sheet }),
      ...(endSheet === undefined ? {} : { endSheet }),
      from: { row: Math.min(from.row, to.row), col: Math.min(from.col, to.col) },
      to: { row: Math.max(from.row, to.row), col: Math.max(from.col, to.col) },
    };
  }

  #primary(): Node {
    const token = this.#peek();
    switch (token.type) {
      case 'num':
        this.#next();
        return { t: 'num', v: token.value };
      case 'str':
        this.#next();
        return { t: 'str', v: token.value };
      case 'err':
        this.#next();
        return { t: 'err', v: token.value };
      case 'sheet':
      case 'ref':
      case 'colRange':
      case 'rowRange':
        return this.#reference();
      case 'ident': {
        this.#next();
        if (token.call) {
          this.#expect('(');
          return this.#withDepth(token.pos, () => ({ t: 'call', name: token.value.toUpperCase(), args: this.#arguments() }));
        }
        const upper = token.value.toUpperCase();
        if (upper === 'TRUE') return { t: 'bool', v: true };
        if (upper === 'FALSE') return { t: 'bool', v: false };
        return { t: 'name', name: upper };
      }
      case 'op': {
        if (token.value === '(') {
          this.#next();
          return this.#withDepth(token.pos, () => {
            const inner = this.#comparison();
            this.#expect(')');
            return inner;
          });
        }
        if (token.value === '{') return this.#withDepth(token.pos, () => this.#arrayConstant());
        throw new FormulaSyntaxError(`Unexpected "${token.value}"`, token.pos);
      }
      case 'eof':
        throw new FormulaSyntaxError('The formula ends too soon', token.pos);
    }
  }

  #arrayElement(): Node {
    const token = this.#peek();
    if (token.type === 'op' && (token.value === '-' || token.value === '+')) {
      this.#next();
      const num = this.#next();
      if (num.type !== 'num') {
        throw new FormulaSyntaxError('Array constants may only contain literal values', num.pos);
      }
      return { t: 'unary', op: token.value, arg: { t: 'num', v: num.value } };
    }
    if (token.type === 'num') {
      this.#next();
      return { t: 'num', v: token.value };
    }
    if (token.type === 'str') {
      this.#next();
      return { t: 'str', v: token.value };
    }
    if (token.type === 'err') {
      this.#next();
      return { t: 'err', v: token.value };
    }
    if (token.type === 'ident' && !token.call) {
      const upper = token.value.toUpperCase();
      if (upper === 'TRUE' || upper === 'FALSE') {
        this.#next();
        return { t: 'bool', v: upper === 'TRUE' };
      }
    }
    throw new FormulaSyntaxError('Array constants may only contain literal values', token.pos);
  }

  #arrayConstant(): Node {
    this.#expect('{');
    const rows: Node[][] = [[]];
    for (;;) {
      rows[rows.length - 1]!.push(this.#arrayElement());
      if (this.#isOp(',')) {
        this.#next();
      } else if (this.#isOp(';')) {
        this.#next();
        rows.push([]);
      } else {
        this.#expect('}');
        break;
      }
    }
    return { t: 'array', rows };
  }
}

/**
 * Parses a formula.
 *
 * @param text Formula text, with or without its leading `=`.
 * @returns The syntax tree.
 * @throws FormulaSyntaxError when the text is not a formula this evaluator reads.
 */
export function parseFormula(text: string): Node {
  const source = text.startsWith('=') ? text.slice(1) : text;
  if (source.trim() === '') throw new FormulaSyntaxError('The formula is empty', 0);
  return new Parser(tokenize(source)).parse();
}
