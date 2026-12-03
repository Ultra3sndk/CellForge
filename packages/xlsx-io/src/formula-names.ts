/**
 * Function and parameter names, as a file writes them and as a formula shows them.
 *
 * A function added to Excel after 2007 is stored with a prefix: `_xlfn.XLOOKUP`,
 * `_xlfn._xlws.SORT` and `_xlfn._xlws.FILTER`. A name introduced by `LET` or
 * `LAMBDA` is stored as `_xlpm.x`, and the spill reference `A1#` as
 * `_xlfn.ANCHORARRAY(A1)`. Excel displays none of that, and a file that spells
 * `FILTER(` without its prefix opens with `#NAME?` until the cell is edited — so
 * the model holds the formula as it reads, and the prefixes live at this border.
 *
 * The two directions are made to agree: only a name this module adds is one it
 * strips, so a formula that came from a file goes back out as it came in, and
 * every other `_xlfn.` name in a file passes through untouched.
 */

/** Functions stored as `_xlfn._xlws.NAME`. */
const WORKSHEET_FUNCTIONS: ReadonlySet<string> = new Set(['FILTER', 'SORT']);

/** Functions stored as `_xlfn.NAME`. */
const FUTURE_FUNCTIONS: ReadonlySet<string> = new Set([
  'ANCHORARRAY',
  'BYCOL',
  'BYROW',
  'CHOOSECOLS',
  'CHOOSEROWS',
  'CONCAT',
  'DROP',
  'EXPAND',
  'HSTACK',
  'IFNA',
  'ISOMITTED',
  'LAMBDA',
  'LET',
  'MAKEARRAY',
  'MAP',
  'RANDARRAY',
  'REDUCE',
  'SCAN',
  'SEQUENCE',
  'SORTBY',
  'TAKE',
  'TOCOL',
  'TOROW',
  'UNIQUE',
  'VSTACK',
  'WRAPCOLS',
  'WRAPROWS',
  'XLOOKUP',
  'XMATCH',
]);

type Piece =
  | { readonly kind: 'text'; readonly text: string }
  | { readonly kind: 'quoted'; readonly text: string }
  | { readonly kind: 'word'; text: string; parameter?: boolean }
  | { readonly kind: 'char'; readonly text: string };

const WORD_START = /[\p{L}_]/u;
const WORD_PART = /[\p{L}\p{N}_.]/u;
const CELL_WORD = /^\$?[A-Za-z]{1,3}\$?\d+$/;
const CELL_AT = /\$?[A-Za-z]{1,3}\$?\d+/y;

/** Splits a formula into text in quotes, words, and everything else, losing nothing. */
function split(formula: string): Piece[] {
  const pieces: Piece[] = [];
  let at = 0;
  while (at < formula.length) {
    const char = formula[at]!;
    if (char === '"' || char === "'") {
      // A doubled quote is an escaped one, in text and in a sheet name alike.
      let end = at + 1;
      while (end < formula.length) {
        if (formula[end] === char) {
          if (formula[end + 1] === char) {
            end += 2;
            continue;
          }
          break;
        }
        end += 1;
      }
      pieces.push({ kind: char === '"' ? 'text' : 'quoted', text: formula.slice(at, end + 1) });
      at = end + 1;
    } else if (char === '$' || WORD_START.test(char)) {
      // A reference may carry `$` markers, which are not part of a word elsewhere.
      CELL_AT.lastIndex = at;
      const cell = CELL_AT.exec(formula);
      if (cell !== null && !WORD_PART.test(formula[at + cell[0].length] ?? ' ')) {
        pieces.push({ kind: 'word', text: cell[0] });
        at += cell[0].length;
        continue;
      }
      if (char === '$') {
        pieces.push({ kind: 'char', text: char });
        at += 1;
        continue;
      }
      let end = at + 1;
      while (end < formula.length && WORD_PART.test(formula[end]!)) end += 1;
      pieces.push({ kind: 'word', text: formula.slice(at, end) });
      at = end;
    } else {
      pieces.push({ kind: 'char', text: char });
      at += 1;
    }
  }
  return pieces;
}

function join(pieces: readonly Piece[]): string {
  return pieces.map((piece) => (piece.kind === 'word' && piece.parameter === true ? `_xlpm.${piece.text}` : piece.text)).join('');
}

/** Index of the next piece that is not a space, or -1. */
function nextSignificant(pieces: readonly Piece[], from: number): number {
  for (let index = from; index < pieces.length; index += 1) {
    if (!(pieces[index]!.kind === 'char' && /\s/.test(pieces[index]!.text))) return index;
  }
  return -1;
}

function isCall(pieces: readonly Piece[], index: number): boolean {
  const next = nextSignificant(pieces, index + 1);
  return next >= 0 && pieces[next]!.text === '(';
}

/** Reports whether the word at `index` is used as a sheet name (`Data!A1` or `Data:Other!A1`). */
function isSheetPrefix(pieces: readonly Piece[], index: number): boolean {
  const next = nextSignificant(pieces, index + 1);
  if (next < 0) return false;
  if (pieces[next]!.text === '!') return true;
  if (pieces[next]!.text === ':') {
    const afterColon = nextSignificant(pieces, next + 1);
    if (afterColon >= 0 && pieces[afterColon]!.kind === 'word') {
      const afterSecond = nextSignificant(pieces, afterColon + 1);
      if (afterSecond >= 0 && pieces[afterSecond]!.text === '!') return true;
    }
  }
  return false;
}

/**
 * Rewrites a formula as it reads in a file into the formula Excel shows.
 *
 * @param formula Formula text from a file, without its leading `=`.
 * @returns The same formula without the prefixes this module adds when writing.
 */
export function fromFileFormula(formula: string): string {
  if (!/_xl/i.test(formula)) return formula;
  const pieces = split(formula);
  let changed = false;
  pieces.forEach((piece, index) => {
    if (piece.kind !== 'word') return;
    const parameter = /^_xlpm\.(.+)$/i.exec(piece.text);
    if (parameter !== null) {
      piece.text = parameter[1]!;
      changed = true;
      return;
    }
    const future = /^_xlfn\.(_xlws\.)?([A-Za-z0-9]+)$/i.exec(piece.text);
    if (future === null || !isCall(pieces, index)) return;
    const name = future[2]!.toUpperCase();
    const known = future[1] === undefined ? FUTURE_FUNCTIONS.has(name) : WORKSHEET_FUNCTIONS.has(name);
    if (!known) return;
    piece.text = name;
    changed = true;
  });
  return changed ? join(pieces) : formula;
}

interface Scope {
  readonly fn: 'LET' | 'LAMBDA';
  readonly open: number;
  /** For each argument, the word it consists of (when it is only that), and whether its value is a lambda. */
  readonly args: { word?: number; lambda: boolean; first?: number }[];
}

interface DelimiterFrame {
  readonly kind: '(' | '{' | '[';
  readonly scope?: Scope;
}

/** Marks the names `LET` and `LAMBDA` declare, wherever they are used inside the call. */
function markParameters(pieces: Piece[]): void {
  const open: DelimiterFrame[] = [];
  const scopes: { scope: Scope; close: number }[] = [];
  const bracketDepth = new Array<number>(pieces.length).fill(0);
  let squareDepth = 0;

  pieces.forEach((piece, index) => {
    bracketDepth[index] = squareDepth;
    if (piece.kind === 'char' && (piece.text === '(' || piece.text === '{' || piece.text === '[')) {
      if (piece.text === '[') {
        squareDepth += 1;
        bracketDepth[index] = squareDepth;
      }
      if (piece.text === '(') {
        let before = index - 1;
        while (before >= 0 && pieces[before]!.kind === 'char' && /\s/.test(pieces[before]!.text)) before -= 1;
        const word = before < 0 ? undefined : pieces[before];
        const name = word?.kind === 'word' ? word.text.toUpperCase().replace(/^_XLFN\./, '') : undefined;
        if (name === 'LET' || name === 'LAMBDA') {
          open.push({ kind: '(', scope: { fn: name, open: index, args: [{ lambda: false }] } });
          return;
        }
      }
      // Record that the enclosing LET/LAMBDA argument is non-simple if it had content.
      const enclosing = open[open.length - 1]?.scope;
      if (enclosing !== undefined) {
        const argument = enclosing.args[enclosing.args.length - 1]!;
        if (argument.first === undefined) argument.first = index;
        else delete argument.word;
      }
      open.push({ kind: piece.text });
      return;
    }
    if (piece.kind === 'char' && (piece.text === ')' || piece.text === '}' || piece.text === ']')) {
      const expected = piece.text === ')' ? '(' : piece.text === '}' ? '{' : '[';
      if (piece.text === ']' && squareDepth > 0) squareDepth -= 1;
      for (let top = open.length - 1; top >= 0; top -= 1) {
        if (open[top]!.kind === expected) {
          const frame = open.splice(top)[0]!;
          if (frame.scope !== undefined) scopes.push({ scope: frame.scope, close: index });
          break;
        }
      }
      return;
    }
    const scope = open[open.length - 1]?.scope;
    if (scope === undefined) return;
    if (piece.kind === 'char' && piece.text === ',') {
      scope.args.push({ lambda: false });
      return;
    }
    const argument = scope.args[scope.args.length - 1]!;
    if (piece.kind === 'char' && /\s/.test(piece.text)) return;
    if (argument.first === undefined) {
      argument.first = index;
      if (piece.kind === 'word') {
        argument.word = index;
        argument.lambda = piece.text.toUpperCase().replace(/^_XLFN\./, '') === 'LAMBDA';
      }
    } else {
      // Anything after the first piece means the argument is an expression, not a name.
      delete argument.word;
    }
  });

  // Apply outer scopes before inner scopes so a parameter bound to a callable
  // outer parameter or shadowing a name is resolved deterministically.
  scopes.sort((left, right) => left.scope.open - right.scope.open);

  for (const { scope, close } of scopes) {
    const declared = new Map<string, boolean>();
    const count = scope.args.length;
    if (scope.fn === 'LET' ? count < 3 || count % 2 === 0 : count < 1) continue;
    scope.args.slice(0, -1).forEach((argument, position) => {
      if (scope.fn === 'LET' && position % 2 === 1) return;
      if (argument.word === undefined) return;
      const word = pieces[argument.word] as Extract<Piece, { kind: 'word' }>;
      if (CELL_WORD.test(word.text)) return;
      // In `LAMBDA`, any parameter may hold a function value (higher-order `LAMBDA(fn,x,fn(x))`).
      // In `LET`, the value that follows the name says whether it is bound to a lambda.
      const value = scope.fn === 'LET' ? scope.args[position + 1] : undefined;
      declared.set(word.text.toUpperCase(), scope.fn === 'LAMBDA' || value?.lambda === true);
    });
    for (let index = scope.open + 1; index < close; index += 1) {
      const piece = pieces[index]!;
      if (piece.kind !== 'word' || piece.text.includes('.')) continue;
      // Never prefix structured-reference column names inside `[...]` or sheet prefixes before `!`.
      if (bracketDepth[index]! > 0 || isSheetPrefix(pieces, index)) continue;
      const callable = declared.get(piece.text.toUpperCase());
      if (callable === undefined) continue;
      if (isCall(pieces, index) && !callable) continue;
      piece.parameter = true;
    }
  }
}

/** Finds the start index of any sheet/workbook prefix immediately before `cellIndex` (when preceded by `!`). */
function sheetPrefixStart(pieces: readonly Piece[], cellIndex: number): number {
  if (cellIndex < 2 || pieces[cellIndex - 1]?.text !== '!') return cellIndex;
  const beforeBang = pieces[cellIndex - 2]!;
  if (beforeBang.kind === 'quoted') return cellIndex - 2;
  if (beforeBang.kind !== 'word') return cellIndex;
  let start = cellIndex - 2;
  // 3D sheet range: `Sheet1:Sheet3!A1#`
  if (start >= 2 && pieces[start - 1]?.text === ':' && pieces[start - 2]?.kind === 'word') {
    start -= 2;
  }
  // External workbook prefix: `[1]Sheet1!A1#` or `[book.xlsx]Sheet1:Sheet3!A1#`
  if (start >= 2 && pieces[start - 1]?.text === ']') {
    let cursor = start - 2;
    while (cursor >= 0 && pieces[cursor]!.text !== '[' && pieces[cursor]!.text !== ']') {
      cursor -= 1;
    }
    if (cursor >= 0 && pieces[cursor]!.text === '[') {
      start = cursor;
    }
  }
  return start;
}

/**
 * Rewrites a formula as Excel shows it into the formula a file stores.
 *
 * @param formula Formula text, without its leading `=`.
 * @returns The same formula with the prefixes Excel expects on newer functions,
 *   on the names `LET` and `LAMBDA` declare, and on the spill reference.
 */
export function toFileFormula(formula: string): string {
  // Cheap exit: nothing here applies to a formula without a call or a spill reference.
  if (!/[\p{L}_][\p{L}\p{N}_.]*\s*\(|#/u.test(formula)) return formula;
  const pieces = split(formula);
  let changed = false;

  // Mark `LET`/`LAMBDA` parameters first so a parameter shadowing a future
  // function name (e.g. `LAMBDA(filter,filter(1))`) is prefixed `_xlpm.`, not `_xlfn.`.
  markParameters(pieces);

  pieces.forEach((piece, index) => {
    if (piece.kind !== 'word' || piece.parameter === true || !isCall(pieces, index)) return;
    const name = piece.text.toUpperCase();
    if (WORKSHEET_FUNCTIONS.has(name)) {
      piece.text = `_xlfn._xlws.${name}`;
      changed = true;
    } else if (FUTURE_FUNCTIONS.has(name)) {
      piece.text = `_xlfn.${name}`;
      changed = true;
    }
  });

  // `A1#` is stored as a call, with its sheet (and external/3D prefix) inside the parentheses.
  for (let index = pieces.length - 2; index >= 0; index -= 1) {
    const piece = pieces[index]!;
    const after = pieces[index + 1]!;
    if (piece.kind !== 'word' || !CELL_WORD.test(piece.text) || after.text !== '#') continue;
    const next = pieces[index + 2];
    if (next !== undefined && (next.kind === 'word' || next.text === '/')) continue;
    const start = sheetPrefixStart(pieces, index);
    const sheet = pieces
      .slice(start, index)
      .map((entry) => entry.text)
      .join('');
    pieces.splice(start, index + 2 - start, { kind: 'char', text: `_xlfn.ANCHORARRAY(${sheet}${piece.text})` });
    changed = true;
  }

  const result = join(pieces);
  return changed || result !== formula ? result : formula;
}
