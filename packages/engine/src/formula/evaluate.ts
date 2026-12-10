/**
 * Evaluation of a parsed formula.
 *
 * The evaluator knows nothing of workbooks: references are read through a
 * {@link Host}, which is what lets the same code run against a model, a test
 * fixture, or the grid. `LET`, `LAMBDA`, `IF`, `IFERROR` and `IFNA` are evaluated
 * here because they are lazy or bind names; every other function is eager and
 * lives in `functions.ts`.
 */

import {
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  columnIndexToName,
  type CellRef,
} from '@cellforge/model';

import { getFunction, type FunctionContext } from './functions.js';
import { FormulaSyntaxError, parseFormula, type BinaryOperator, type Node } from './parser.js';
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
  /**
   * Resolves a contiguous 3D worksheet range (`Sheet1:Sheet3`) in workbook tab order.
   */
  sheetRange?(startName: string, endName: string): string[] | undefined;
  /**
   * Returns the highest populated row/column of a worksheet to clamp whole-column (`A:A`)
   * and whole-row (`1:1`) references cleanly.
   */
  usedBounds?(sheetId: string): { maxRow: number; maxCol: number };
  /**
   * Returns the raw formula text (without leading `=`) stored in a cell, for
   * `FORMULATEXT` and `ISFORMULA`.
   */
  cellFormula?(sheetId: string, ref: CellRef): string | undefined;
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
      case 'ref':
        return evaluateRef(node, context);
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
    case 'ROW':
      return rowForm(args, context);
    case 'COLUMN':
      return columnForm(args, context);
    case 'AREAS':
      return areasForm(args);
    case 'ISREF':
      return isRefForm(args, context);
    case 'FORMULATEXT':
      return formulaTextForm(args, context);
    case 'ISFORMULA':
      return isFormulaForm(args, context);
    case 'INDIRECT':
      return indirectForm(args, context);
    case 'OFFSET':
      return offsetForm(args, context);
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

function clampRefBounds(
  node: Extract<Node, { readonly t: 'ref' }>,
  sheetId: string,
  host: Host,
): { from: CellRef; to: CellRef } {
  if (node.wholeCol !== true && node.wholeRow !== true) {
    return { from: node.from, to: node.to };
  }
  const used = host.usedBounds?.(sheetId) ?? { maxRow: 999, maxCol: 25 };
  if (node.wholeCol === true) {
    return {
      from: { row: 0, col: node.from.col },
      to: { row: Math.max(0, Math.min(node.to.row, used.maxRow)), col: node.to.col },
    };
  }
  return {
    from: { row: node.from.row, col: 0 },
    to: { row: node.to.row, col: Math.max(0, Math.min(node.to.col, used.maxCol)) },
  };
}

function evaluateRef(node: Extract<Node, { readonly t: 'ref' }>, context: EvalContext): Value {
  if (node.endSheet !== undefined && node.sheet !== undefined) {
    const sheetIds = context.host.sheetRange?.(node.sheet, node.endSheet);
    if (sheetIds === undefined || sheetIds.length === 0) return error('#REF!');
    const stacked: Item[][] = [];
    let totalCells = 0;
    for (const sheetId of sheetIds) {
      const { from, to } = clampRefBounds(node, sheetId, context.host);
      const count = (to.row - from.row + 1) * (to.col - from.col + 1);
      totalCells += count;
      if (totalCells > MAX_ARRAY_CELLS) return error('#NUM!');
      const val = context.host.range(sheetId, from, to);
      const rows = toRows(val);
      for (const r of rows) stacked.push(r);
    }
    return arrayOf(stacked);
  }
  const sheetId = node.sheet === undefined ? context.sheetId : context.host.sheetId(node.sheet);
  if (sheetId === undefined) return error('#REF!');
  const { from, to } = clampRefBounds(node, sheetId, context.host);
  const cells = (to.row - from.row + 1) * (to.col - from.col + 1);
  if (cells > MAX_ARRAY_CELLS) return error('#NUM!');
  return context.host.range(sheetId, from, to);
}

function rowForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length > 1) return error('#VALUE!');
  const arg = args[0];
  if (arg === undefined || arg === null) return (context.at?.row ?? 0) + 1;
  if (arg.t !== 'ref') return error('#VALUE!');
  const sheetId = arg.sheet === undefined ? context.sheetId : context.host.sheetId(arg.sheet);
  if (sheetId === undefined) return error('#REF!');
  const { from, to } = clampRefBounds(arg, sheetId, context.host);
  if (from.row === to.row) return from.row + 1;
  const rows: Item[][] = [];
  for (let r = from.row; r <= to.row; r += 1) rows.push([r + 1]);
  return arrayOf(rows);
}

function columnForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length > 1) return error('#VALUE!');
  const arg = args[0];
  if (arg === undefined || arg === null) return (context.at?.col ?? 0) + 1;
  if (arg.t !== 'ref') return error('#VALUE!');
  const sheetId = arg.sheet === undefined ? context.sheetId : context.host.sheetId(arg.sheet);
  if (sheetId === undefined) return error('#REF!');
  const { from, to } = clampRefBounds(arg, sheetId, context.host);
  if (from.col === to.col) return from.col + 1;
  const line: Item[] = [];
  for (let c = from.col; c <= to.col; c += 1) line.push(c + 1);
  return arrayOf([line]);
}

function areasForm(args: readonly (Node | null)[]): Value {
  if (args.length !== 1) return error('#VALUE!');
  const arg = args[0];
  if (arg === null || arg === undefined) return error('#VALUE!');
  return arg.t === 'ref' ? 1 : error('#VALUE!');
}

function isRefForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length !== 1) return error('#VALUE!');
  const arg = args[0];
  if (arg === null || arg === undefined) return false;
  if (arg.t === 'ref') {
    const sid = arg.sheet === undefined ? context.sheetId : context.host.sheetId(arg.sheet);
    return sid !== undefined;
  }
  if (arg.t === 'call' && (arg.name === 'INDIRECT' || arg.name === 'OFFSET' || arg.name === 'INDEX')) {
    const val = evaluate(arg, context);
    return !isError(val);
  }
  return false;
}

function formulaTextForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length !== 1) return error('#VALUE!');
  const arg = args[0];
  if (arg === null || arg === undefined || arg.t !== 'ref') return error('#N/A');
  const sheetId = arg.sheet === undefined ? context.sheetId : context.host.sheetId(arg.sheet);
  if (sheetId === undefined) return error('#REF!');
  const formula = context.host.cellFormula?.(sheetId, arg.from);
  return formula === undefined ? error('#N/A') : `=${formula}`;
}

function isFormulaForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length !== 1) return error('#VALUE!');
  const arg = args[0];
  if (arg === null || arg === undefined || arg.t !== 'ref') return error('#VALUE!');
  const sheetId = arg.sheet === undefined ? context.sheetId : context.host.sheetId(arg.sheet);
  if (sheetId === undefined) return error('#REF!');
  return context.host.cellFormula?.(sheetId, arg.from) !== undefined;
}

function convertR1C1Cell(token: string, at: CellRef): string | undefined {
  const m = /^R(?:\[(-?\d+)\]|(\d+))?C(?:\[(-?\d+)\]|(\d+))?$/i.exec(token.trim());
  if (m === null) return undefined;
  const row =
    m[1] !== undefined ? at.row + Number(m[1]) : m[2] !== undefined ? Number(m[2]) - 1 : at.row;
  const col =
    m[3] !== undefined ? at.col + Number(m[3]) : m[4] !== undefined ? Number(m[4]) - 1 : at.col;
  if (row < 0 || row > MAX_ROW_INDEX || col < 0 || col > MAX_COLUMN_INDEX) return undefined;
  return `${columnIndexToName(col)}${row + 1}`;
}

function r1c1ToA1(raw: string, at: CellRef): string | undefined {
  const bang = raw.lastIndexOf('!');
  const prefix = bang >= 0 ? raw.slice(0, bang + 1) : '';
  const body = bang >= 0 ? raw.slice(bang + 1) : raw;
  const parts = body.split(':');
  if (parts.length === 1) {
    const a1 = convertR1C1Cell(parts[0]!, at);
    return a1 === undefined ? undefined : `${prefix}${a1}`;
  }
  if (parts.length === 2) {
    const left = convertR1C1Cell(parts[0]!, at);
    const right = convertR1C1Cell(parts[1]!, at);
    return left === undefined || right === undefined ? undefined : `${prefix}${left}:${right}`;
  }
  return undefined;
}

function indirectForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length < 1 || args.length > 2) return error('#VALUE!');
  const rawNode = args[0];
  if (rawNode === null || rawNode === undefined) return error('#REF!');
  const rawVal = scalarOf(evaluate(rawNode, context));
  if (isError(rawVal)) return rawVal;
  const text = toText(rawVal);
  if (isError(text)) return text;
  const trimmed = text.trim();
  if (trimmed === '') return error('#REF!');

  let a1Style = true;
  if (args[1] !== undefined && args[1] !== null) {
    const flagVal = scalarOf(evaluate(args[1], context));
    if (isError(flagVal)) return flagVal;
    const b = toBoolean(flagVal);
    if (isError(b)) return b;
    a1Style = b;
  }

  const refText = a1Style ? trimmed : r1c1ToA1(trimmed, context.at ?? { row: 0, col: 0 });
  if (refText === undefined) return error('#REF!');
  let parsed: Node;
  try {
    parsed = parseFormula(refText);
  } catch (err) {
    if (err instanceof FormulaSyntaxError) return error('#REF!');
    throw err;
  }
  if (parsed.t !== 'ref' && parsed.t !== 'name') return error('#REF!');
  return evaluate(parsed, context);
}

function offsetForm(args: readonly (Node | null)[], context: EvalContext): Value {
  if (args.length < 3 || args.length > 5) return error('#VALUE!');
  const refNode = args[0];
  if (refNode === null || refNode === undefined || refNode.t !== 'ref') return error('#VALUE!');
  const sheetId = refNode.sheet === undefined ? context.sheetId : context.host.sheetId(refNode.sheet);
  if (sheetId === undefined) return error('#REF!');

  const readInt = (node: Node | null | undefined, fallback?: number): number | ReturnType<typeof error> => {
    if (node === null || node === undefined) {
      return fallback === undefined ? error('#VALUE!') : fallback;
    }
    const val = scalarOf(evaluate(node, context));
    if (isError(val)) return val;
    const num = toNumber(val);
    return isError(num) ? num : Math.trunc(num);
  };

  const rowOff = readInt(args[1]);
  if (isError(rowOff)) return rowOff;
  const colOff = readInt(args[2]);
  if (isError(colOff)) return colOff;
  const baseH = refNode.to.row - refNode.from.row + 1;
  const baseW = refNode.to.col - refNode.from.col + 1;
  const height = readInt(args[3], baseH);
  if (isError(height)) return height;
  const width = readInt(args[4], baseW);
  if (isError(width)) return width;

  if (height <= 0 || width <= 0) return error('#REF!');
  const startRow = refNode.from.row + rowOff;
  const startCol = refNode.from.col + colOff;
  const endRow = startRow + height - 1;
  const endCol = startCol + width - 1;
  if (startRow < 0 || startCol < 0 || endRow > MAX_ROW_INDEX || endCol > MAX_COLUMN_INDEX) {
    return error('#REF!');
  }
  if (height * width > MAX_ARRAY_CELLS) return error('#NUM!');
  return context.host.range(sheetId, { row: startRow, col: startCol }, { row: endRow, col: endCol });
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
