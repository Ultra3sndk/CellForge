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

import { getFunction, type FunctionContext } from './functions.js';
import type { BinaryOperator, Node } from './parser.js';
import {
  MAX_ARRAY_CELLS,
  arrayOf,
  broadcastShape,
  compareItems,
  equalItems,
  error,
  isArray,
  isError,
  isLambda,
  isMultiCellArray,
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
  /**
   * Resolves a workbook- or sheet-scoped defined name.
   *
   * @param sheetId Worksheet currently being evaluated (sheet-scoped names take priority).
   * @param name Upper-cased defined name.
   * @param at Cell currently being evaluated, if any.
   * @returns Evaluated value of the defined name, or `undefined` when not defined.
   */
  resolveName?(sheetId: string, name: string, at?: CellRef): Value | undefined;
}

/** Where a formula is being evaluated. */
export interface EvalContext {
  readonly host: Host;
  /** Worksheet the formula lives on. */
  readonly sheetId: string;
  /** Cell holding the formula, used for implicit intersection (`@`). */
  readonly at?: CellRef;
  /** Names bound by `LET` and by lambda parameters, upper-cased. */
  readonly scope: ReadonlyMap<string, Value>;
  /** Lambda parameter names omitted when invoked, upper-cased. */
  readonly omitted?: ReadonlySet<string>;
  /** Shared by every nested evaluation of one formula. */
  readonly state: { depth: number; steps: number };
}

/** Deepest recursive evaluation allowed before aborting with `#CALC!`. */
const MAX_DEPTH = 256;

/** Maximum evaluation steps per formula to stop exponential lambda recursion. */
const MAX_EVAL_STEPS = 500_000;

/**
 * Evaluates a formula tree.
 *
 * @param node Tree to evaluate.
 * @param context Host, sheet and names in scope.
 * @returns Its value; an error is a value, never an exception.
 */
export function evaluate(node: Node, context: EvalContext): Value {
  if (context.state.depth >= MAX_DEPTH) return error('#CALC!');
  context.state.steps += 1;
  if (context.state.steps > MAX_EVAL_STEPS) return error('#CALC!');
  context.state.depth += 1;
  try {
    switch (node.t) {
      case 'num':
        return Number.isFinite(node.v) ? (node.v === 0 ? 0 : node.v) : error('#NUM!');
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
        if (bound !== undefined) return bound;
        const defined = context.host.resolveName?.(context.sheetId, node.name, context.at);
        return defined === undefined ? error('#NAME?') : defined;
      }
      case 'unary': {
        if (node.op === '@') return intersect(node.arg, context);
        const value = evaluate(node.arg, context);
        if (node.op === '+') {
          if (isMultiCellArray(value) || isLambda(value)) return value;
          return isArray(value) ? (value.rows[0]?.[0] ?? null) : value;
        }
        return mapValue(value, (item) => {
          const number = toNumber(item);
          if (isError(number)) return number;
          const negated = -number;
          return Number.isFinite(negated) ? (negated === 0 ? 0 : negated) : error('#NUM!');
        });
      }
      case 'percent':
        return mapValue(evaluate(node.arg, context), (item) => {
          const number = toNumber(item);
          if (isError(number)) return number;
          const scaled = number / 100;
          return Number.isFinite(scaled) ? (scaled === 0 ? 0 : scaled) : error('#NUM!');
        });
      case 'binary':
        return zipValues(evaluate(node.left, context), evaluate(node.right, context), (a, b) => operate(node.op, a, b));
      case 'array':
        return arrayConstant(node, context);
      case 'spill': {
        if (node.arg.t !== 'ref') return error('#REF!');
        if (node.arg.from.row !== node.arg.to.row || node.arg.from.col !== node.arg.to.col) return error('#VALUE!');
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
  } finally {
    context.state.depth -= 1;
  }
}

function intersect(arg: Node, context: EvalContext): Value {
  if (arg.t === 'ref') {
    const sheetId = arg.sheet === undefined ? context.sheetId : context.host.sheetId(arg.sheet);
    if (sheetId === undefined) return error('#REF!');
    if (arg.from.row === arg.to.row && arg.from.col === arg.to.col) {
      return scalarOf(context.host.range(sheetId, arg.from, arg.to));
    }
    if (context.at !== undefined) {
      if (arg.from.col === arg.to.col && context.at.row >= arg.from.row && context.at.row <= arg.to.row) {
        const cell = { row: context.at.row, col: arg.from.col };
        return scalarOf(context.host.range(sheetId, cell, cell));
      }
      if (arg.from.row === arg.to.row && context.at.col >= arg.from.col && context.at.col <= arg.to.col) {
        const cell = { row: arg.from.row, col: context.at.col };
        return scalarOf(context.host.range(sheetId, cell, cell));
      }
    }
    return scalarOf(context.host.range(sheetId, arg.from, arg.from));
  }
  return scalarOf(evaluate(arg, context));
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
  if (context.state.depth >= MAX_DEPTH) return error('#CALC!');
  context.state.steps += 1;
  if (context.state.steps > MAX_EVAL_STEPS) return error('#CALC!');
  const scope = new Map(lambda.scope);
  const omitted = new Set(lambda.omitted);
  lambda.params.forEach((name, index) => {
    const argument = args[index];
    if (argument === undefined) {
      scope.delete(name);
      omitted.add(name);
    } else {
      scope.set(name, argument);
      omitted.delete(name);
    }
  });
  context.state.depth += 1;
  try {
    return evaluate(lambda.body, { ...context, scope, omitted });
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
    case 'ISOMITTED':
      return isOmittedForm(args, context);
    case 'IF':
      return ifForm(args, context);
    case 'IFS':
      return ifsForm(args, context);
    case 'SWITCH':
      return switchForm(args, context);
    case 'CHOOSE':
      return chooseForm(args, context);
    case 'IFERROR':
    case 'IFNA':
      return recover(name, args, context);
    default:
      break;
  }

  const implementation = getFunction(name);
  if (implementation === undefined) {
    const defined = context.host.resolveName?.(context.sheetId, name, context.at);
    if (defined !== undefined) {
      if (isLambda(defined)) {
        return callLambda(defined, args.map((arg) => (arg === null ? undefined : evaluate(arg, context))), context);
      }
      return isError(defined) ? defined : error('#VALUE!');
    }
    return error('#NAME?');
  }
  const values = args.map((arg) => (arg === null ? undefined : evaluate(arg, context)));
  const functionContext: FunctionContext = {
    apply: (lambda, applied) => callLambda(lambda, applied, context),
    exhausted: () => context.state.steps > MAX_EVAL_STEPS,
  };
  return implementation(values, functionContext);
}

/** The name a `LET` or `LAMBDA` parameter slot holds, or `undefined` when it is not one. */
function nameOf(node: Node | null): string | undefined {
  return node !== null && node.t === 'name' ? node.name : undefined;
}

function isOmittedForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length !== 1) return error('#VALUE!');
  const [target] = args;
  if (target === null || target === undefined) return error('#VALUE!');
  if (target.t === 'name') {
    if (context.omitted?.has(target.name)) return true;
    if (context.scope.has(target.name)) return false;
    return error('#NAME?');
  }
  const evaluated = evaluate(target, context);
  return isError(evaluated) ? evaluated : false;
}

function letForm(args: readonly (Node | null)[], context: EvalContext): Value {
  // Pairs of name and value, then the calculation: an even count has no calculation.
  if (args.length < 3 || args.length % 2 === 0) return error('#VALUE!');
  const scope = new Map(context.scope);
  const omitted = new Set(context.omitted);
  const declared = new Set<string>();
  for (let index = 0; index < args.length - 1; index += 2) {
    const name = nameOf(args[index] ?? null);
    const expression = args[index + 1];
    if (name === undefined || expression === null || expression === undefined || declared.has(name)) {
      return error('#VALUE!');
    }
    declared.add(name);
    scope.set(name, evaluate(expression, { ...context, scope, omitted }));
    omitted.delete(name);
  }
  const body = args[args.length - 1];
  if (body === null || body === undefined) return error('#VALUE!');
  return evaluate(body, { ...context, scope, omitted });
}

function lambdaForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length === 0) return error('#VALUE!');
  const body = args[args.length - 1];
  if (body === null || body === undefined) return error('#VALUE!');
  const params: string[] = [];
  const seen = new Set<string>();
  for (const parameter of args.slice(0, -1)) {
    const name = nameOf(parameter);
    if (name === undefined || seen.has(name)) return error('#VALUE!');
    seen.add(name);
    params.push(name);
  }
  // A snapshot: a name `LET` binds to this very lambda is not in scope inside it, so a lambda cannot call itself.
  return { kind: 'lambda', params, body, scope: new Map(context.scope), omitted: new Set(context.omitted) };
}

function ifForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length < 2 || args.length > 3) return error('#VALUE!');
  const [conditionNode, thenNode, elseNode] = args;
  const condition = conditionNode === null || conditionNode === undefined ? 0 : evaluate(conditionNode, context);
  const elseFallback: Value = args.length === 3 ? 0 : false;
  const branch = (node: Node | null | undefined, otherwise: Value): Value =>
    node === null || node === undefined ? otherwise : evaluate(node, context);

  if (!isMultiCellArray(condition)) {
    const item = isArray(condition)
      ? (condition.rows[0]?.[0] ?? null)
      : isLambda(condition)
        ? error('#CALC!')
        : condition;
    const truth = toBoolean(item);
    if (isError(truth)) return truth;
    return truth ? branch(thenNode, 0) : branch(elseNode, elseFallback);
  }

  // An array condition chooses cell by cell, so both branches are needed whole and broadcast in 2D.
  const whenTrue = branch(thenNode, 0);
  const whenFalse = branch(elseNode, elseFallback);
  const cRows = condition.rows;
  const tRows = toRows(whenTrue);
  const fRows = toRows(whenFalse);
  const { height, width } = broadcastShape([cRows, tRows, fRows]);
  if (height * width > MAX_ARRAY_CELLS) return error('#NUM!');

  const rows: Item[][] = [];
  for (let r = 0; r < height; r += 1) {
    const row: Item[] = [];
    for (let c = 0; c < width; c += 1) {
      const item = itemAt(cRows, r, c);
      if (item === undefined) {
        row.push(error('#N/A'));
        continue;
      }
      const truth = toBoolean(item);
      if (isError(truth)) {
        row.push(truth);
        continue;
      }
      row.push(itemAt(truth ? tRows : fRows, r, c) ?? error('#N/A'));
    }
    rows.push(row);
  }
  return arrayOf(rows);
}

function ifsForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length < 2 || args.length % 2 !== 0) return error('#VALUE!');
  for (let i = 0; i < args.length; i += 2) {
    const condNode = args[i];
    const valNode = args[i + 1];
    const condVal = condNode === null || condNode === undefined ? false : evaluate(condNode, context);
    const condItem = scalarOf(condVal);
    if (isError(condItem)) return condItem;
    const truth = toBoolean(condItem);
    if (isError(truth)) return truth;
    if (truth) {
      return valNode === null || valNode === undefined ? 0 : evaluate(valNode, context);
    }
  }
  return error('#N/A');
}

function switchForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length < 3) return error('#VALUE!');
  const exprNode = args[0];
  const expr = scalarOf(exprNode === null || exprNode === undefined ? null : evaluate(exprNode, context));
  if (isError(expr)) return expr;
  const hasDefault = args.length % 2 === 0;
  const pairEnd = hasDefault ? args.length - 1 : args.length;
  for (let i = 1; i < pairEnd; i += 2) {
    const matchNode = args[i];
    const resultNode = args[i + 1];
    const candidate = scalarOf(matchNode === null || matchNode === undefined ? null : evaluate(matchNode, context));
    if (isError(candidate)) continue;
    if (equalItems(expr, candidate)) {
      return resultNode === null || resultNode === undefined ? 0 : evaluate(resultNode, context);
    }
  }
  if (hasDefault) {
    const fallbackNode = args[args.length - 1];
    return fallbackNode === null || fallbackNode === undefined ? 0 : evaluate(fallbackNode, context);
  }
  return error('#N/A');
}

function chooseForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length < 2) return error('#VALUE!');
  const idxNode = args[0];
  const idxVal = scalarOf(idxNode === null || idxNode === undefined ? null : evaluate(idxNode, context));
  if (isError(idxVal)) return idxVal;
  const idxNum = toNumber(idxVal);
  if (isError(idxNum)) return idxNum;
  const index = Math.trunc(idxNum);
  if (index < 1 || index >= args.length) return error('#VALUE!');
  const picked = args[index];
  return picked === null || picked === undefined ? 0 : evaluate(picked, context);
}

function recover(name: 'IFERROR' | 'IFNA', args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length !== 2) return error('#VALUE!');
  const [valueNode, fallbackNode] = args;
  const value = valueNode === null || valueNode === undefined ? 0 : evaluate(valueNode, context);
  if (isLambda(value)) return value;
  const caught = (item: Item): boolean => isError(item) && (name === 'IFERROR' || item.code === '#N/A');

  if (!isMultiCellArray(value)) {
    const item = isArray(value) ? (value.rows[0]?.[0] ?? null) : value;
    if (!caught(item)) return value;
    return fallbackNode === null || fallbackNode === undefined ? 0 : evaluate(fallbackNode, context);
  }

  const fallback = fallbackNode === null || fallbackNode === undefined ? 0 : evaluate(fallbackNode, context);
  const vRows = value.rows;
  const fRows = toRows(fallback);
  const { height, width } = broadcastShape([vRows, fRows]);
  if (height * width > MAX_ARRAY_CELLS) return error('#NUM!');

  const rows: Item[][] = [];
  for (let r = 0; r < height; r += 1) {
    const row: Item[] = [];
    for (let c = 0; c < width; c += 1) {
      const item = itemAt(vRows, r, c);
      if (item === undefined) row.push(error('#N/A'));
      else if (caught(item)) row.push(itemAt(fRows, r, c) ?? error('#N/A'));
      else row.push(item);
    }
    rows.push(row);
  }
  return arrayOf(rows);
}

function arrayConstant(node: Extract<Node, { t: 'array' }>, context: EvalContext): Value {
  let width = 0;
  for (const row of node.rows) {
    if (row.length > width) width = row.length;
  }
  if (node.rows.length * width > MAX_ARRAY_CELLS) return error('#NUM!');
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

function finiteOrNum(value: number): Item {
  return Number.isFinite(value) ? (value === 0 ? 0 : value) : error('#NUM!');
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
      return finiteOrNum(a + b);
    case '-':
      return finiteOrNum(a - b);
    case '*':
      return finiteOrNum(a * b);
    case '/':
      return b === 0 ? error('#DIV/0!') : finiteOrNum(a / b);
    case '^': {
      if (a === 0 && b === 0) return error('#NUM!');
      if (a === 0 && b < 0) return error('#DIV/0!');
      return finiteOrNum(a ** b);
    }
  }
}
