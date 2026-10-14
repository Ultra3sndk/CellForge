/**
 * Evaluation of a parsed formula.
 *
 * The evaluator knows nothing of workbooks: references are read through a
 * {@link Host}, which is what lets the same code run against a model, a test
 * fixture, or the grid. `LET`, `LAMBDA`, `IF`, `IFERROR` and `IFNA` are evaluated
 * here because they are lazy or bind names; every other function is eager and
 * lives in `functions.ts`.
 */

import type { CellRef } from '@cellforge/model';

import { FUNCTIONS, type FunctionContext } from './functions.js';
import type { BinaryOperator, Node } from './parser.js';
import {
  MAX_ARRAY_CELLS,
  arrayOf,
  compareItems,
  equalItems,
  error,
  isArray,
  isError,
  isLambda,
  itemAt,
  mapValue,
  toBoolean,
  toNumber,
  toRows,
  toText,
  zipValues,
  type Item,
  type LambdaValue,
  type Value,
} from './values.js';

/** What the evaluator asks of whatever holds the cells. */
export interface Host {
  /**
   * Finds a worksheet by name.
   *
   * @param name Worksheet name, matched without regard to case.
   * @returns Its identifier, or `undefined` when there is none.
   */
  sheetId(name: string): string | undefined;
  /**
   * Reads a rectangle of cells.
   *
   * @param sheetId Worksheet to read.
   * @param from Top-left cell.
   * @param to Bottom-right cell.
   * @returns The value of a single cell, an array for a range.
   */
  range(sheetId: string, from: CellRef, to: CellRef): Value;
  /**
   * Reads the whole spill of the formula in a cell (`A1#`).
   *
   * @param sheetId Worksheet to read.
   * @param anchor Cell holding the formula.
   * @returns The spilled array, or the error when the cell does not spill.
   */
  spill(sheetId: string, anchor: CellRef): Value;
}

/** Where a formula is being evaluated. */
export interface EvalContext {
  readonly host: Host;
  /** Worksheet the formula lives on. */
  readonly sheetId: string;
  /** Names bound by `LET` and by lambda parameters, upper-cased. */
  readonly scope: ReadonlyMap<string, Value>;
  /** Shared by every nested evaluation of one formula. */
  readonly state: { depth: number };
}

/** Deepest call of lambdas inside lambdas: past this, a formula is recursing. */
const MAX_DEPTH = 200;

/**
 * Evaluates a formula tree.
 *
 * @param node Tree to evaluate.
 * @param context Host, sheet and names in scope.
 * @returns Its value; an error is a value, never an exception.
 */
export function evaluate(node: Node, context: EvalContext): Value {
  switch (node.t) {
    case 'num':
      return node.v;
    case 'str':
      return node.v;
    case 'bool':
      return node.v;
    case 'err':
      return error(node.v);
    case 'ref': {
      const sheetId = node.sheet === undefined ? context.sheetId : context.host.sheetId(node.sheet);
      if (sheetId === undefined) return error('#REF!');
      const cells = (node.to.row - node.from.row + 1) * (node.to.col - node.from.col + 1);
      if (cells > MAX_ARRAY_CELLS) return error('#NUM!');
      return context.host.range(sheetId, node.from, node.to);
    }
    case 'name': {
      const bound = context.scope.get(node.name);
      return bound === undefined ? error('#NAME?') : bound;
    }
    case 'unary': {
      const value = evaluate(node.arg, context);
      if (node.op === '+') return value;
      return mapValue(value, (item) => {
        const number = toNumber(item);
        return isError(number) ? number : -number;
      });
    }
    case 'percent':
      return mapValue(evaluate(node.arg, context), (item) => {
        const number = toNumber(item);
        return isError(number) ? number : number / 100;
      });
    case 'binary':
      return zipValues(evaluate(node.left, context), evaluate(node.right, context), (a, b) => operate(node.op, a, b));
    case 'array':
      return arrayConstant(node, context);
    case 'spill': {
      if (node.arg.t !== 'ref') return error('#REF!');
      const sheetId = node.arg.sheet === undefined ? context.sheetId : context.host.sheetId(node.arg.sheet);
      return sheetId === undefined ? error('#REF!') : context.host.spill(sheetId, node.arg.from);
    }
    case 'invoke': {
      const callee = evaluate(node.callee, context);
      if (!isLambda(callee)) return isError(callee) ? callee : error('#VALUE!');
      return callLambda(callee, node.args.map((arg) => (arg === null ? undefined : evaluate(arg, context))), context);
    }
    case 'call':
      return call(node.name, node.args, context);
  }
}

/**
 * Applies a lambda to arguments.
 *
 * @param lambda Function to apply.
 * @param args Argument values; a missing one leaves its parameter unbound.
 * @param context Where the call is made, for the host and the recursion guard.
 * @returns What the body evaluates to.
 */
export function callLambda(lambda: LambdaValue, args: readonly (Value | undefined)[], context: EvalContext): Value {
  if (args.length > lambda.params.length) return error('#VALUE!');
  if (context.state.depth >= MAX_DEPTH) return error('#NUM!');
  const scope = new Map(lambda.scope);
  lambda.params.forEach((name, index) => {
    const argument = args[index];
    if (argument === undefined) scope.delete(name);
    else scope.set(name, argument);
  });
  context.state.depth += 1;
  try {
    return evaluate(lambda.body, { ...context, scope });
  } finally {
    context.state.depth -= 1;
  }
}

function call(name: string, args: readonly (Node | null)[], context: EvalContext): Value {
  // A name bound to a lambda is called like a function: `LET(f, LAMBDA(x, x*2), f(3))`.
  const bound = context.scope.get(name);
  if (bound !== undefined) {
    if (!isLambda(bound)) return error('#VALUE!');
    return callLambda(bound, args.map((arg) => (arg === null ? undefined : evaluate(arg, context))), context);
  }

  switch (name) {
    case 'ANCHORARRAY': {
      // What a file stores for `A1#`.
      const [target] = args;
      return args.length === 1 && target !== null && target !== undefined
        ? evaluate({ t: 'spill', arg: target }, context)
        : error('#VALUE!');
    }
    case 'LET':
      return letForm(args, context);
    case 'LAMBDA':
      return lambdaForm(args, context);
    case 'IF':
      return ifForm(args, context);
    case 'IFERROR':
    case 'IFNA':
      return recover(name, args, context);
    default:
      break;
  }

  const implementation = FUNCTIONS.get(name);
  if (implementation === undefined) return error('#NAME?');
  const values = args.map((arg) => (arg === null ? undefined : evaluate(arg, context)));
  const functionContext: FunctionContext = {
    apply: (lambda, applied) => callLambda(lambda, applied, context),
  };
  return implementation(values, functionContext);
}

/** The name a `LET` or `LAMBDA` parameter slot holds, or `undefined` when it is not one. */
function nameOf(node: Node | null): string | undefined {
  return node !== null && node.t === 'name' ? node.name : undefined;
}

function letForm(args: readonly (Node | null)[], context: EvalContext): Value {
  // Pairs of name and value, then the calculation: an even count has no calculation.
  if (args.length < 3 || args.length % 2 === 0) return error('#VALUE!');
  const scope = new Map(context.scope);
  for (let index = 0; index < args.length - 1; index += 2) {
    const name = nameOf(args[index] ?? null);
    const expression = args[index + 1];
    if (name === undefined || expression === null || expression === undefined) return error('#VALUE!');
    scope.set(name, evaluate(expression, { ...context, scope }));
  }
  const body = args[args.length - 1];
  if (body === null || body === undefined) return error('#VALUE!');
  return evaluate(body, { ...context, scope });
}

function lambdaForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length === 0) return error('#VALUE!');
  const body = args[args.length - 1];
  if (body === null || body === undefined) return error('#VALUE!');
  const params: string[] = [];
  for (const parameter of args.slice(0, -1)) {
    const name = nameOf(parameter);
    if (name === undefined) return error('#VALUE!');
    params.push(name);
  }
  // A snapshot: a name `LET` binds to this very lambda is not in scope inside it, so a lambda cannot call itself.
  return { kind: 'lambda', params, body, scope: new Map(context.scope) };
}

function ifForm(args: readonly (Node | null)[], context: EvalContext): Value {
  const [conditionNode, thenNode, elseNode] = args;
  if (args.length < 2 || args.length > 3 || conditionNode === null || conditionNode === undefined) return error('#VALUE!');
  const condition = evaluate(conditionNode, context);
  const branch = (node: Node | null | undefined, otherwise: Value): Value =>
    node === null || node === undefined ? otherwise : evaluate(node, context);

  if (!isArray(condition)) {
    const truth = toBoolean(isLambda(condition) ? error('#CALC!') : condition);
    if (isError(truth)) return truth;
    return truth ? branch(thenNode, 0) : branch(elseNode, false);
  }

  // An array condition chooses cell by cell, so both branches are needed whole.
  const whenTrue = branch(thenNode, 0);
  const whenFalse = args.length === 3 ? branch(elseNode, false) : false;
  const rows = condition.rows.map((row, r) =>
    row.map((item, c) => {
      const truth = toBoolean(item);
      if (isError(truth)) return truth;
      return pick(truth ? whenTrue : whenFalse, r, c);
    }),
  );
  return arrayOf(rows);
}

function recover(name: 'IFERROR' | 'IFNA', args: readonly (Node | null)[], context: EvalContext): Value {
  const [valueNode, fallbackNode] = args;
  if (args.length !== 2 || valueNode === null || valueNode === undefined || fallbackNode === null || fallbackNode === undefined) {
    return error('#VALUE!');
  }
  const value = evaluate(valueNode, context);
  const caught = (item: Item): boolean => isError(item) && (name === 'IFERROR' || item.code === '#N/A');
  if (!isArray(value)) {
    if (!caught(isLambda(value) ? error('#CALC!') : value)) return value;
    return evaluate(fallbackNode, context);
  }
  if (!value.rows.some((row) => row.some(caught))) return value;
  const fallback = evaluate(fallbackNode, context);
  return arrayOf(value.rows.map((row, r) => row.map((item, c) => (caught(item) ? scalarOf(pick(fallback, r, c)) : item))));
}

function arrayConstant(node: Extract<Node, { t: 'array' }>, context: EvalContext): Value {
  const width = Math.max(...node.rows.map((row) => row.length));
  const rows = node.rows.map((row) => {
    const items: Item[] = row.map((element) => scalarOf(evaluate(element, context)));
    while (items.length < width) items.push(error('#N/A'));
    return items;
  });
  return arrayOf(rows);
}

/** The single item a value stands for: an array gives its first cell, a lambda is no value. */
function scalarOf(value: Value): Item {
  if (isLambda(value)) return error('#CALC!');
  if (isArray(value)) return value.rows[0]?.[0] ?? null;
  return value;
}

/** The item at a position of a value, repeating a single row or column across the rest. */
function pick(value: Value, row: number, col: number): Item {
  return itemAt(toRows(value), row, col) ?? error('#N/A');
}

function operate(op: BinaryOperator, left: Item, right: Item): Item {
  if (isError(left)) return left;
  if (isError(right)) return right;

  switch (op) {
    case '&': {
      const a = toText(left);
      const b = toText(right);
      return isError(a) ? a : isError(b) ? b : a + b;
    }
    case '=':
      return equalItems(left, right);
    case '<>':
      return !equalItems(left, right);
    case '<':
    case '>':
    case '<=':
    case '>=': {
      // Blank takes the type of what it is compared with.
      const a = left === null ? (typeof right === 'string' ? '' : typeof right === 'boolean' ? false : 0) : left;
      const b = right === null ? (typeof left === 'string' ? '' : typeof left === 'boolean' ? false : 0) : right;
      const order = compareItems(a, b);
      return op === '<' ? order < 0 : op === '>' ? order > 0 : op === '<=' ? order <= 0 : order >= 0;
    }
    default:
      break;
  }

  const a = toNumber(left);
  if (isError(a)) return a;
  const b = toNumber(right);
  if (isError(b)) return b;
  switch (op) {
    case '+':
      return a + b;
    case '-':
      return a - b;
    case '*':
      return a * b;
    case '/':
      return b === 0 ? error('#DIV/0!') : a / b;
    case '^': {
      if (a === 0 && b < 0) return error('#DIV/0!');
      const power = a ** b;
      return Number.isFinite(power) ? power : error('#NUM!');
    }
    default:
      return error('#VALUE!');
  }
}
