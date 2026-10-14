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
  'DROP',
  'EXPAND',
  'HSTACK',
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

const WORD_START = /[A-Za-z_]/;
const WORD_PART = /[A-Za-z0-9_.]/;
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

/**
 * Rewrites a formula as it reads in a file into the formula Excel shows.
 *
 * @param formula Formula text from a file, without its leading `=`.
 * @returns The same formula without the prefixes this module adds when writing.
 */
export function fromFileFormula(formula: string): string {
  if (!formula.includes('_xl')) return formula;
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

/** Marks the names `LET` and `LAMBDA` declare, wherever they are used inside the call. */
function markParameters(pieces: Piece[]): void {
  const open: (Scope | undefined)[] = [];
  const scopes: { scope: Scope; close: number }[] = [];

  pieces.forEach((piece, index) => {
    if (piece.kind === 'char' && piece.text === '(') {
      let before = index - 1;
      while (before >= 0 && pieces[before]!.kind === 'char' && /\s/.test(pieces[before]!.text)) before -= 1;
      const word = before < 0 ? undefined : pieces[before];
      const name = word?.kind === 'word' ? word.text.toUpperCase().replace(/^_XLFN\./, '') : undefined;
      open.push(name === 'LET' || name === 'LAMBDA' ? { fn: name, open: index, args: [{ lambda: false }] } : undefined);
      return;
    }
    if (piece.kind === 'char' && piece.text === ')') {
      const scope = open.pop();
      if (scope !== undefined) scopes.push({ scope, close: index });
      return;
    }
    const scope = open[open.length - 1];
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

  for (const { scope, close } of scopes) {
    const declared = new Map<string, boolean>();
    const count = scope.args.length;
    if (scope.fn === 'LET' ? count < 3 || count % 2 === 0 : count < 1) continue;
    scope.args.slice(0, -1).forEach((argument, position) => {
      if (scope.fn === 'LET' && position % 2 === 1) return;
      if (argument.word === undefined) return;
      const word = pieces[argument.word] as Extract<Piece, { kind: 'word' }>;
      if (CELL_WORD.test(word.text)) return;
      // In a `LET`, the value that follows the name says whether the name is called like a function.
      const value = scope.fn === 'LET' ? scope.args[position + 1] : undefined;
      declared.set(word.text.toUpperCase(), value?.lambda === true);
    });
    for (let index = scope.open + 1; index < close; index += 1) {
      const piece = pieces[index]!;
      if (piece.kind !== 'word' || piece.text.includes('.')) continue;
      const lambda = declared.get(piece.text.toUpperCase());
      if (lambda === undefined) continue;
      if (isCall(pieces, index) && !lambda) continue;
      piece.parameter = true;
    }
  }
}

/**
 * Rewrites a formula as Excel shows it into the formula a file stores.
 *
 * @param formula Formula text, without its leading `=`.
 * @returns The same formula with the prefixes Excel expects on newer functions,
 *   on the names `LET` and `LAMBDA` declare, and on the spill reference.
 */
export function toFileFormula(formula: string): string {
  // Cheap exit: nothing here applies to a formula without a call, a name or a spill reference.
  if (!/[A-Za-z_]\w*\s*\(|#/.test(formula)) return formula;
  const pieces = split(formula);
  let changed = false;

  pieces.forEach((piece, index) => {
    if (piece.kind !== 'word' || !isCall(pieces, index)) return;
    const name = piece.text.toUpperCase();
    if (WORKSHEET_FUNCTIONS.has(name)) {
      piece.text = `_xlfn._xlws.${name}`;
      changed = true;
    } else if (FUTURE_FUNCTIONS.has(name)) {
      piece.text = `_xlfn.${name}`;
      changed = true;
    }
  });

  // `A1#` is stored as a call, with its sheet inside the parentheses.
  for (let index = pieces.length - 2; index >= 0; index -= 1) {
    const piece = pieces[index]!;
    const after = pieces[index + 1]!;
    if (piece.kind !== 'word' || !CELL_WORD.test(piece.text) || after.text !== '#') continue;
    const next = pieces[index + 2];
    if (next !== undefined && (next.kind === 'word' || next.text === '/')) continue;
    const before = pieces[index - 1];
    const bang = before?.text === '!' ? pieces[index - 2] : undefined;
    const sheet = bang !== undefined && (bang.kind === 'word' || bang.kind === 'quoted') ? bang.text + '!' : '';
    const start = sheet === '' ? index : index - 2;
    pieces.splice(start, index + 2 - start, { kind: 'char', text: `_xlfn.ANCHORARRAY(${sheet}${piece.text})` });
    changed = true;
  }

  const prefixed = pieces.map((piece) => piece.text).join('');
  markParameters(pieces);
  const result = join(pieces);
  return changed || result !== prefixed ? result : formula;
}
